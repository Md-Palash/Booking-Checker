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
      pages.push(tc.items.filter(t => t.str.trim()).map(t => ({ s: t.str.trim(), x: t.transform[4], y: h - t.transform[5], w: t.width || 0 })));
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

  // column headers of the ERP work order; data items are assigned to the nearest header (by centre), so small layout shifts do not matter
  const COLDEF = [["sl", /^SL$/], ["po", /^PO/], ["style", /^STYLE$/], ["fg", /^FG$/], ["name", /^ITEM NAME$/], ["code", /^PDM/], ["desc", /^DESCRIPTION$/], ["color", /^ITEM COLOR$/], ["ccode", /^COLOR$/], ["size", /^ITEM$/], ["book", /^BOOK$/], ["unit", /^UNIT$/], ["gmt", /^GMT$/], ["rem", /^REMARKS/]];
  const DEFAULT_CENTERS = { sl: 22, po: 65, style: 121, fg: 168, name: 211, code: 274, desc: 363, color: 456, ccode: 530, size: 595, book: 650, unit: 682, gmt: 720, rem: 780 };
  function headerCenters(pg, rem) {
    const band = pg.filter(i => Math.abs(i.y - rem.y) <= 4), C = {};
    for (const [k, re] of COLDEF) { const it = band.find(i => re.test(i.s)); if (it) C[k] = it.x + (it.w || 0) / 2; }
    const need = ["sl", "style", "fg", "name", "code", "desc", "color", "size", "book", "unit", "gmt"];
    return need.every(k => C[k] != null) ? C : DEFAULT_CENTERS;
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
      const CT = headerCenters(pg, rem), keys = Object.keys(CT);
      for (const l of toLines(pg)) {
        if (l.y < hb || l.y >= foot) continue;
        const cell = {};
        for (const i of l.it) { const c = i.x + (i.w || 0) / 2; let bk = keys[0]; for (const k of keys) if (Math.abs(CT[k] - c) < Math.abs(CT[bk] - c)) bk = k; (cell[bk] = cell[bk] || []).push(i.s); }
        const t = k => (cell[k] || []).join(" ");
        const mid = l.it.filter(i => i.x >= CT.ccode - 30 && i.x < CT.book - 15).map(i => i.s).join(" ");
        if (mid.startsWith("SUB") || mid.includes("TOTAL")) continue;
        if (/^\d+$/.test(t("sl")) && /^\d+$/.test(t("style"))) {
          cur = { sl: +t("sl"), style: t("style"), fg: t("fg"), name: t("name"), code: t("code"), desc: t("desc"), color: t("color"), rows: [] };
          groups.push(cur);
        } else if (cur && t("name")) cur.name += " " + t("name");
        const sz = t("size"), bq = t("book"), gq = t("gmt");
        if (cur && /^\d/.test(sz) && /^\d+$/.test(bq) && /^\d+$/.test(gq)) cur.rows.push({ size: sz, book: +bq, gmt: +gq, unit: t("unit").toUpperCase() });
      }
    }
    return { head, groups };
  }

  // Order file: find the sheet and header row by column NAMES (Style, Color, Size, 1st ..., 2nd ...), wherever they are.
  const hn = s => String(s == null ? "" : s).toLowerCase().replace(/[^a-z0-9]/g, "");
  function readOrder(sheets) {
    let best = null;
    for (const sh of sheets) {
      for (let r = 0; r < Math.min(sh.rows.length, 30); r++) {
        const H = sh.rows[r].map(hn);
        const ci = { style: H.indexOf("style"), color: H.findIndex(h => h == "color" || h == "colour"), size: H.indexOf("size"),
          q1: H.findIndex(h => /^1st(qty|quantity|order|forecast)?$/.test(h)), q2: H.findIndex(h => /^2nd(qty|quantity|order|forecast)?$/.test(h)) };
        if (ci.style < 0 || ci.color < 0 || ci.size < 0 || ci.q1 < 0) continue;
        let score = sh.rows.length - r;
        if (/sku|breakdown|order/i.test(sh.name)) score += 1e6;
        if (/hangtag|sms|pps|forwarder|instruction|material/i.test(sh.name)) score -= 1e6;
        if (!best || score > best.score) best = { score, sh, r, ci };
        break;
      }
    }
    if (!best) throw new Error("Could not find a sheet with Style, Color, Size and 1st Qty columns in the order file");
    const q1 = {}, q2 = {}, { sh, r, ci } = best; let n = 0;
    for (const row of sh.rows.slice(r + 1)) {
      const st = parseInt(row[ci.style]), col = String(row[ci.color] == null ? "" : row[ci.color]).trim(), sz = String(row[ci.size] == null ? "" : row[ci.size]).trim();
      if (isNaN(st) || !col || !sz) continue;
      const k = `${st}|${norm(col)}|${sz}`; q1[k] = +row[ci.q1] || 0; q2[k] = ci.q2 >= 0 ? +row[ci.q2] || 0 : 0; n++;
    }
    return { q1, q2, sheet: sh.name, rows: n, has2nd: ci.q2 >= 0 };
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
    const mk = (g, e, row, iss, nts) => {
      const booked = row ? row.book : 0, req = e ? e.required : 0, f = [...iss];
      const min = e ? Math.ceil(req - 1e-9) - P.t : 0, max = e ? roundUp(req, step(e.unit, P)) * (1 + P.s) : 0;
      if (!e) f.push({ c: "Size", m: "Size not in BOM/order for this style and color" });
      else if (!row) f.push({ c: "Booked", m: "Not booked" });
      else {
        if (booked < min) f.push({ c: "Booked", m: `Short by ${min - booked}` });
        if (booked > max + 1e-9) f.push({ c: "Booked", m: `Over limit (max ${Math.floor(max)})` });
        if (row.gmt !== e.gmt) f.push({ c: "GMT qty", m: `GMT qty ${row.gmt} but order says ${e.gmt}` });
      }
      if (row && row.n > 1) f.push({ c: "Size", m: `Duplicate rows for size (${row.n})` });
      const msgs = [...f.map(x => x.m), ...nts.map(x => "Note: " + x.m)];
      res.push({ Style: g ? g.style : e.style, Color: g ? g.fg : e.color, "Item name": g ? g.name : e.name, Description: g ? g.desc : e.desc, "Item code": g ? g.code : e.code, "Item color": g ? g.color : e.itemColor, Size: row ? row.size : e.size, Unit: e ? e.unit : (row ? row.unit : ""), "GMT qty": row ? row.gmt : "", "GMT per order": e ? e.gmt : "", Booked: booked, Required: e ? Math.round(req * 100) / 100 : 0, Min: e ? min : "", Max: e ? Math.floor(max) : "", Status: f.length ? "FAIL" : "PASS", Issues: [...new Set(msgs)].join("; "), _bad: [...new Set(f.map(x => x.c))], _note: [...new Set(nts.map(x => x.c))] });
    };
    for (const g of bk.groups) {
      const iss = [], nts = [], cands = bom.filter(i => i.style == g.style && i.code == g.code), nm = norm(g.name).replace("ZIPPER", "");
      const rem = i => norm(remarkOf(i, dm));
      let b = cands.length == 1 ? cands[0] : cands.find(i => rem(i) && nm.includes(rem(i)));
      if (b) { const r = remarkOf(b, dm); if (r && !nm.includes(norm(r))) iss.push({ c: "Item name", m: `Item name "${g.name}" does not match BOM "${r}"` }); }
      else if (cands.length) {
        const stem = nm.replace(/\d+$/, ""); b = cands.find(i => rem(i).replace(/\d+$/, "") && stem.endsWith(rem(i).replace(/\d+$/, "")));
        if (b) iss.push({ c: "Item name", m: `Item name says "${g.name}" but BOM says "${remarkOf(b, dm)}"` });
      }
      const rows = {}; for (const r of g.rows) { const k = sk(r.size), o = rows[k] || (rows[k] = { size: r.size, book: 0, gmt: 0, n: 0, unit: r.unit }); o.book += r.book; o.gmt += r.gmt; o.n++; }
      if (!b) { iss.push({ c: "Item name", m: "No matching BOM FACTORY line for this style/item" }); for (const k in rows) mk(g, null, rows[k], iss, nts); continue; }
      const bc = b.cols.find(c => norm(c) == norm(g.fg)), cm = mp(b.cols, b.ic);
      if (!bc) { iss.push({ c: "Color", m: `Garment color ${g.fg} not in BOM for style ${g.style}` }); for (const k in rows) mk(g, null, rows[k], iss, nts); continue; }
      if (cm && norm(cm[bc]) != norm(g.color)) iss.push({ c: "Item color", m: `Item color ${g.color} but BOM says ${cm[bc]}` });
      const d = norm(dm[g.code]), gd = norm(g.desc);
      if (gd && !(d.startsWith(gd) || gd.startsWith(d))) nts.push({ c: "Description", m: `Description "${g.desc}" differs from BOM "${dm[g.code]}"` });
      const ex = exp.filter(e => e.style == g.style && norm(e.color) == norm(bc) && e.no == b.no); ex.forEach(e => seen.add(e));
      const exk = {}; ex.forEach(e => exk[e.sk] = e);
      for (const k of new Set([...Object.keys(rows), ...Object.keys(exk)])) {
        const gi = [...iss], row = rows[k], e = exk[k];
        if (row && e && row.unit && row.unit != e.unit) gi.push({ c: "Unit", m: `Unit ${row.unit} but BOM unit is ${e.unit}` });
        mk(g, e, row, gi, nts);
      }
    }
    for (const e of exp) if (!seen.has(e)) mk(null, e, null, [], []);
    return res;
  }

  // Excel report with mismatched cells in red (notes in amber). ExcelJS is passed in so this also runs in Node tests.
  function buildCheckWorkbook(ExcelJS, rows, cols) {
    const wb = new ExcelJS.Workbook(), ws = wb.addWorksheet("Check");
    ws.addRow(cols);
    ws.getRow(1).eachCell(c => { c.font = { bold: true, color: { argb: "FFFFFFFF" } }; c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F3864" } }; });
    for (const r of rows) {
      const row = ws.addRow(cols.map(c => r[c] === undefined ? "" : r[c]));
      cols.forEach((c, i) => {
        const cell = row.getCell(i + 1);
        if (r._bad.includes(c) || (c == "Status" && r.Status == "FAIL")) { cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF8CBC7" } }; cell.font = { bold: true, color: { argb: "FFB42318" } }; }
        else if (r._note.includes(c)) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF1B8" } };
        else if (c == "Status") cell.font = { bold: true, color: { argb: "FF157F3B" } };
      });
    }
    cols.forEach((c, i) => ws.getColumn(i + 1).width = c == "Issues" ? 70 : c == "Description" || c == "Item name" ? 30 : 13);
    ws.views = [{ state: "frozen", ySplit: 1 }];
    return wb;
  }

  const api = { norm, sk, readPdf, parseBom, parseBooking, readOrder, descMap, expand, createBooking, checkBooking, buildCheckWorkbook };
  if (typeof module !== "undefined") module.exports = api; else root.Core = api;
})(typeof self !== "undefined" ? self : this);
