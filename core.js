/* Booking core: PDF/XLSX parsing, booking creation, booking checking. Works in browser and Node. */
(function (root) {
  const norm = s => String(s == null ? "" : s).toUpperCase().replace(/[^A-Z0-9]/g, "");
  const sk = s => norm(s).replace(/CM$/, "");
  const M_TO_YD = 1.0936133;
  const uinfo = (code, u) => (u == "M" && code.startsWith("6") ? ["YD", M_TO_YD] : [u, 1]);
  const mp = (a, b) => a.length == b.length ? Object.fromEntries(a.map((k, i) => [k, b[i]]))
    : b.length == 1 ? Object.fromEntries(a.map(k => [k, b[0]]))
    : b.length == 0 ? Object.fromEntries(a.map(k => [k, ""])) : null;

  async function readPdf(lib, data, opts) {
    const pdf = await lib.getDocument(Object.assign({ data }, opts || {})).promise, pages = [];
    for (let i = 1; i <= pdf.numPages; i++) {
      const pg = await pdf.getPage(i), h = pg.getViewport({ scale: 1 }).height, tc = await pg.getTextContent();
      pages.push(tc.items.filter(t => t.str.trim()).map(t => ({ s: t.str.trim(), x: t.transform[4], y: h - t.transform[5] })));
    }
    return pages;
  }
  function toLines(items) {
    const a = [...items].sort((p, q) => p.y - q.y), L = [];
    for (const it of a) { const l = L[L.length - 1]; if (l && Math.abs(it.y - l.y) <= 3) l.it.push(it); else L.push({ y: it.y, it: [it] }); }
    return L.map(l => ({ y: l.y, it: l.it.sort((p, q) => p.x - q.x) }));
  }
  const lineText = l => l.it.map(i => i.s).join(" ").replace(/\s+/g, " ").trim();

  function parseBom(pages) {
    const out = []; let style, cols = [], sizes = [], pend = null;
    for (const pg of pages) for (const l of toLines(pg)) {
      const ln = lineText(l); let m = ln.match(/^20\d\d SS (\d+)/); if (m) style = m[1];
      m = ln.match(/^COLOR (.*?) SIZE ((?:XS|S|US6)\b.*)$/);
      if (m) { cols = m[1].split(" ").filter(Boolean); sizes = m[2].split(" ").filter(Boolean); continue; }
      m = ln.match(/^(FACTORY|MONTBELL) (\d+) (\w+) (.+?) ([\d.]+) (PCS|M|ROLL|SET)(?: \*)? ([\d.]+) ([\d.]+) ([\d.]+) ([\d.]+)$/);
      if (m) { pend = { style, group: m[1], no: +m[2], code: m[3], text: m[4], yld: +m[5], unit: m[6], loss: +m[9], cols, sizes }; continue; }
      if (pend && ln.startsWith("COLOR") && ln.includes(" SIZE")) {
        const r = ln.replace("COLOR", ""), i = r.indexOf(" SIZE");
        pend.ic = r.slice(0, i).split(" ").filter(Boolean); pend.vals = r.slice(i + 5).split(" ").filter(Boolean);
        out.push(pend); pend = null;
      }
    }
    return out;
  }

  function parseBooking(pages) {
    const groups = [], head = {}; let cur = null;
    const all = pages.map(p => p.map(i => i.s).join(" ")).join(" ");
    head.po = (all.match(/\b(STX-[\w-]+)/) || all.match(/PO REF#\s*:?\s*([A-Z]{2,}-\S+)/) || [])[1] || "";
    head.book = (all.match(/Book No\s*:\s*(\d+)/) || [])[1] || "";
    head.total = (all.match(/TOTAL\s*:\s*(\d+)/) || [])[1] || "";
    for (const pg of pages) {
      const rem = pg.find(i => i.s.startsWith("REMARKS")); if (!rem) continue;
      const hb = rem.y + 20, foot = Math.max(...pg.filter(i => i.s.startsWith("POWERED")).map(i => i.y)) - 3;
      for (const l of toLines(pg)) {
        if (l.y < hb || l.y >= foot) continue;
        const t = (a, b) => l.it.filter(i => i.x >= a && i.x < b).map(i => i.s).join(" ");
        const mid = t(560, 640); if (mid.startsWith("SUB") || mid.includes("TOTAL")) continue;
        const sl = t(0, 40);
        if (/^\d+$/.test(sl) && /^\d+$/.test(t(100, 140))) {
          cur = { sl: +sl, style: t(100, 140), fg: t(150, 185), name: t(186, 256), code: t(256, 312), desc: t(312, 440), color: t(445, 520), rows: [] };
          groups.push(cur);
        } else if (cur && t(186, 256)) cur.name += " " + t(186, 256);
        const sz = t(575, 625), bq = t(635, 668), gq = t(705, 740);
        if (cur && /^\d/.test(sz) && /^\d+$/.test(bq) && /^\d+$/.test(gq)) cur.rows.push({ size: sz, book: +bq, gmt: +gq, unit: t(668, 700).toUpperCase() });
      }
    }
    return { head, groups };
  }

  function readOrder(rows) {
    const q1 = {}, q2 = {};
    for (const r of rows) {
      if (r.Style === undefined || r.Style === "" || isNaN(parseInt(r.Style))) continue;
      const k = `${parseInt(r.Style)}|${norm(r.Color)}|${String(r.Size).trim()}`;
      q1[k] = +r["1st Qty"] || 0; q2[k] = +r["2nd Forecast"] || 0;
    }
    return { q1, q2 };
  }
  const qty = (od, basis, k) => (basis.includes("1") ? od.q1[k] || 0 : 0) + (basis.includes("2") ? od.q2[k] || 0 : 0);

  // description = words common to every BOM line of that code; remark = the rest (e.g. BACK POCKET FIN 16)
  function descMap(bom) {
    const g = {}, o = {};
    for (const i of bom) (g[i.code] = g[i.code] || []).push(i.text.split(" "));
    for (const c in g) { let p = g[c][0].slice(); for (const w of g[c]) { let k = 0; while (k < p.length && k < w.length && p[k] == w[k]) k++; p = p.slice(0, k); } o[c] = p.join(" "); }
    return o;
  }
  const remarkOf = (it, dm) => it.text.slice(dm[it.code].length).trim();

  // expected booking rows for one item code: style x color x BOM line x item size
  function expand(bom, od, code, basis, styles) {
    const dm = descMap(bom), out = [];
    for (const it of bom) {
      if (it.code != code || (styles && !styles.has(it.style))) continue;
      const cm = mp(it.cols, it.ic), sm = mp(it.sizes, it.vals); if (!cm || !sm) continue;
      const [u, f] = uinfo(code, it.unit);
      for (const c of it.cols) {
        const agg = {};
        for (const s of it.sizes) { const q = qty(od, basis, `${it.style}|${norm(c)}|${s}`); if (!q) continue; const k = sk(sm[s]); (agg[k] = agg[k] || { size: sm[s], gmt: 0 }).gmt += q; }
        for (const k in agg) {
          const a = agg[k];
          out.push({ style: it.style, color: c, no: it.no, name: remarkOf(it, dm), desc: dm[code], code, itemColor: cm[c], size: a.size, sk: k, gmt: a.gmt, unit: u, required: a.gmt * it.yld * f * (1 + it.loss / 100) });
        }
      }
    }
    const nk = s => (isNaN(+s) ? s : String(1e6 + +s));
    return out.sort((a, b) => a.style.localeCompare(b.style) || a.color.localeCompare(b.color) || a.no - b.no || nk(a.sk).localeCompare(nk(b.sk)));
  }
  const step = (unit, P) => (unit == "YD" ? P.ry : P.r);
  const roundUp = (x, s) => Math.ceil(x / s - 1e-9) * s;

  function createBooking(bom, od, code, basis, P) {
    return expand(bom, od, code, basis, null).map(e => ({ Style: e.style, Color: e.color, "Item name": e.name, "Item code": e.code, Description: e.desc, "Item color": e.itemColor, Size: e.size, Unit: e.unit, "GMT qty": e.gmt, Required: Math.round(e.required * 100) / 100, "Book qty": roundUp(e.required, step(e.unit, P)) }));
  }

  function checkBooking(bom, od, bk, P) {
    const dm = descMap(bom), styles = new Set(bk.groups.map(g => g.style)), codes = [...new Set(bk.groups.map(g => g.code))];
    const exp = []; for (const c of codes) exp.push(...expand(bom, od, c, "1", styles));
    const res = [], seen = new Set();
    const mk = (g, e, row, iss) => {
      const booked = row ? row.book : 0, req = e ? e.required : 0;
      const min = Math.ceil(req - 1e-9) - P.t, max = e ? roundUp(req, step(e.unit, P)) * (1 + P.s) : 0, q = [];
      if (!e) q.push("Size not in BOM/order for this style and color");
      else if (!row) q.push("Not booked");
      else { if (booked < min) q.push(`Short by ${min - booked}`); if (booked > max + 1e-9) q.push(`Over limit (max ${Math.floor(max)})`); }
      const all = [...q, ...iss];
      if (row && e && row.gmt !== e.gmt) all.push(`GMT qty ${row.gmt} but order says ${e.gmt}`);
      if (row && row.n > 1) all.push(`Duplicate rows for size (${row.n})`);
      res.push({ Style: g ? g.style : e.style, Color: g ? g.fg : e.color, "Item name": g ? g.name : e.name, "Item code": g ? g.code : e.code, "Item color": g ? g.color : e.itemColor, Size: row ? row.size : e.size, Unit: e ? e.unit : "", "GMT qty": row ? row.gmt : "", "GMT per order": e ? e.gmt : "", Booked: booked, Required: e ? Math.round(req * 100) / 100 : 0, Min: e ? min : "", Max: e ? Math.floor(max) : "", Status: all.length ? "FAIL" : "PASS", Issues: all.join("; ") });
    };
    for (const g of bk.groups) {
      const iss = [], cands = bom.filter(i => i.style == g.style && i.code == g.code), nm = norm(g.name).replace("ZIPPER", "");
      const rem = i => norm(remarkOf(i, dm));
      let b = cands.length == 1 ? cands[0] : cands.find(i => rem(i) && nm.includes(rem(i)));
      if (b) { const r = remarkOf(b, dm); if (r && !nm.includes(norm(r))) iss.push(`Item name "${g.name}" does not match BOM "${r}"`); }
      else if (cands.length) {
        const stem = nm.replace(/\d+$/, ""); b = cands.find(i => rem(i).replace(/\d+$/, "") && stem.endsWith(rem(i).replace(/\d+$/, "")));
        if (b) iss.push(`Item name says "${g.name}" but BOM says "${remarkOf(b, dm)}"`);
      }
      const rows = {}; for (const r of g.rows) { const k = sk(r.size), o = rows[k] || (rows[k] = { size: r.size, book: 0, gmt: 0, n: 0, unit: r.unit }); o.book += r.book; o.gmt += r.gmt; o.n++; }
      if (!b) { iss.push("No matching BOM FACTORY line for this style/item"); for (const k in rows) mk(g, null, rows[k], iss); continue; }
      const bc = b.cols.find(c => norm(c) == norm(g.fg)), cm = mp(b.cols, b.ic);
      if (!bc) { iss.push(`Garment color ${g.fg} not in BOM for style ${g.style}`); for (const k in rows) mk(g, null, rows[k], iss); continue; }
      if (cm && norm(cm[bc]) != norm(g.color)) iss.push(`Item color ${g.color} but BOM says ${cm[bc]}`);
      const d = norm(dm[g.code]), gd = norm(g.desc);
      if (gd && !(d.startsWith(gd) || gd.startsWith(d))) iss.push(`Description "${g.desc}" differs from BOM "${dm[g.code]}"`);
      const ex = exp.filter(e => e.style == g.style && norm(e.color) == norm(bc) && e.no == b.no); ex.forEach(e => seen.add(e));
      const exk = {}; ex.forEach(e => exk[e.sk] = e);
      for (const k of new Set([...Object.keys(rows), ...Object.keys(exk)])) {
        const gi = [...iss], row = rows[k], e = exk[k];
        if (row && e && row.unit && row.unit != e.unit) gi.push(`Unit ${row.unit} but BOM unit is ${e.unit}`);
        mk(g, e, row, gi);
      }
    }
    for (const e of exp) if (!seen.has(e)) mk(null, e, null, []);
    return res;
  }

  const api = { norm, sk, readPdf, parseBom, parseBooking, readOrder, descMap, expand, createBooking, checkBooking };
  if (typeof module !== "undefined") module.exports = api; else root.Core = api;
})(typeof self !== "undefined" ? self : this);
