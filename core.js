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
    const out = []; let style, cols = [], sizes = [], pend = null, hdr = false;
    for (const pg of pages) for (const l of toLines(pg)) {
      const ln = lineText(l); let m = ln.match(/^20\d\d SS (\d+)/); if (m) style = m[1];
      if (ln.includes("CODE.NO")) { hdr = true; continue; }
      m = ln.match(/^(?:COLOR\s*)?(.*?) SIZE (.+)$/);
      if (hdr && m && !/^(FACTORY|MONTBELL)\b/.test(ln)) { cols = m[1].split(" ").filter(Boolean); sizes = m[2].split(" ").filter(Boolean); hdr = false; continue; }
      m = ln.match(/^(FACTORY|MONTBELL) (\d+) (\w+) (.+?) ([\d.]+) (PCS|M|ROLL|SET)(?: \*)? ([\d.]+) ([\d.]+) ([\d.]+) ([\d.]+)$/);
      if (m) { pend = { style, group: m[1], no: +m[2], code: m[3], text: m[4], yld: +m[5], unit: m[6], price: +m[7], sub: +m[8], loss: +m[9], amt: +m[10], cols, sizes }; continue; }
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
  const num = x => { const t = String(x == null ? "" : x).replace(/,/g, "").trim(); return /^\d+(\.\d+)?$/.test(t) ? parseFloat(t) : null; };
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
        if (mid.startsWith("SUB")) { if (cur) cur.sub = { book: num(t("book")), gmt: num(t("gmt")) }; continue; }
        if (mid.includes("TOTAL")) continue;
        if (/^\d+$/.test(t("sl")) && /^\d+$/.test(t("style"))) {
          cur = { sl: +t("sl"), style: t("style"), fg: t("fg"), name: t("name"), code: t("code"), desc: t("desc"), color: t("color"), rows: [], sub: null };
          groups.push(cur);
        } else if (cur && t("name")) cur.name += " " + t("name");
        const sz = t("size"), bq = num(t("book")), gq = num(t("gmt"));
        if (cur && /^\d/.test(sz) && bq !== null && gq !== null) cur.rows.push({ size: sz, book: bq, gmt: gq, unit: t("unit").toUpperCase() });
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
    const q1 = {}, q2 = {}, list = [], { sh, r, ci } = best; let n = 0, dups = 0;
    for (const row of sh.rows.slice(r + 1)) {
      const st = parseInt(row[ci.style]), col = String(row[ci.color] == null ? "" : row[ci.color]).trim(), sz = String(row[ci.size] == null ? "" : row[ci.size]).trim();
      if (isNaN(st) || !col || !sz) continue;
      const k = `${st}|${norm(col)}|${norm(sz)}`; if (k in q1) dups++;
      q1[k] = +row[ci.q1] || 0; q2[k] = ci.q2 >= 0 ? +row[ci.q2] || 0 : 0; n++; list.push({ style: String(st), color: col, size: sz, q: q1[k] + q2[k] });
    }
    return { q1, q2, list, sheet: sh.name, rows: n, dups, has2nd: ci.q2 >= 0 };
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
        for (const s of it.sizes) { const gk = `${it.style}|${norm(c)}|${norm(s)}`, q = qty(od, basis, gk); if (!q) continue; const k = sk(sm[s]); const o = (agg[k] = agg[k] || { size: sm[s], gmt: 0, gk: [] }); o.gmt += q; o.gk.push(gk); }
        for (const k in agg) {
          const a = agg[k];
          out.push({ style: it.style, color: c, no: it.no, name: remarkOf(it, dm), desc: dm[code], code, itemColor: cm[c], size: a.size, sk: k, gmt: a.gmt, gk: a.gk, unit: u, required: a.gmt * it.yld * f * (1 + it.loss / 100) });
        }
      }
    }
    const nk = s => (isNaN(+s) ? s : String(1e6 + +s));
    return out.sort((a, b) => a.style.localeCompare(b.style) || a.color.localeCompare(b.color) || a.no - b.no || nk(a.sk).localeCompare(nk(b.sk)));
  }
  const step = (unit, P) => (unit == "YD" ? P.ry : P.r);
  const roundUp = (x, s) => Math.ceil(x / s - 1e-9) * s;

  function createBooking(bom, od, code, basis, P) {
    return expand(bom, od, code, basis, null).map(e => ({ Style: e.style, Color: e.color, "Item name": e.name, "Item code": e.code, Description: e.desc, "Item color": e.itemColor, Size: e.size, Unit: e.unit, "GMT qty": e.gmt, Required: Math.round(e.required * 100) / 100, "Book qty": roundUp(e.required, step(e.unit, P)), _gk: e.gk }));
  }

  // FACTORY lines only; drops duplicate BOM lines (same style/line/code/text) and lines without a style
  function cleanBom(items) {
    const seen = new Set(), bom = [], warns = [];
    for (const i of items) {
      if (i.group != "FACTORY") continue;
      if (!i.style) { warns.push(`BOM line ${i.no} ${i.code}: style number not found - line ignored`); continue; }
      const k = `${i.style}|${i.no}|${i.code}|${i.text}`;
      if (seen.has(k)) { warns.push(`BOM style ${i.style} FACTORY ${i.no} ${i.code} appears more than once - first one used`); continue; }
      seen.add(k); bom.push(i);
    }
    return { bom, warns };
  }

  // Data warnings: anything that would otherwise be dropped silently
  function audit(bom, od) {
    const w = [];
    for (const i of bom) {
      const id = `BOM style ${i.style} FACTORY ${i.no} ${i.code}`;
      if (!mp(i.cols, i.ic) || !mp(i.sizes, i.vals)) w.push(`${id}: colour/size values could not be lined up with the colourways/sizes - item NOT included in booking or check`);
      if (Math.abs(i.sub * (1 + i.loss / 100) - i.amt) > 0.011 || Math.abs(i.yld * i.price - i.sub) > i.yld * 0.0051 + 0.0101)
        w.push(`${id}: yield, price and loss do not reproduce the printed amount - please check this BOM line`);
    }
    const byStyle = {};
    for (const i of bom) { const o = byStyle[i.style] || (byStyle[i.style] = { c: new Set(), s: new Set() }); i.cols.forEach(c => o.c.add(norm(c))); i.sizes.forEach(z => o.s.add(norm(z))); }
    const bad = {};
    for (const r of od.list) {
      if (!r.q) continue;
      const o = byStyle[r.style];
      if (!o) { (bad[r.style + "|-"] = bad[r.style + "|-"] || { m: `Order style ${r.style} has quantity but no BOM line - ignored`, n: 0 }).n += r.q; continue; }
      if (!o.c.has(norm(r.color)) || !o.s.has(norm(r.size))) (bad[`${r.style}|${r.color}|${r.size}`] = { m: `Order style ${r.style} colour ${r.color} size ${r.size} not found in BOM - ignored`, n: 0 }).n += r.q;
    }
    for (const k in bad) w.push(`${bad[k].m} (qty ${bad[k].n})`);
    if (od.dups) w.push(`Order file has ${od.dups} duplicate Style/Colour/Size rows - the last one was used`);
    return w;
  }

  // garments covered by a set of booking rows (each garment counted once, even if several items are booked)
  function garmentQty(od, basis, rows) {
    const keys = new Set(); rows.forEach(r => (r._gk || []).forEach(k => keys.add(k)));
    let t = 0; keys.forEach(k => t += qty(od, basis, k)); return t;
  }

  function checkBooking(bom, od, bk, P) {
    const dm = descMap(bom), styles = new Set(bk.groups.map(g => g.style)), codes = [...new Set(bk.groups.map(g => g.code))];
    const exp = []; for (const c of codes) exp.push(...expand(bom, od, c, "1", styles));
    const res = [], used = new Set(), ents = {};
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
    const agg = rs => { const o = {}; for (const r of rs) { const k = sk(r.size), x = o[k] || (o[k] = { size: r.size, book: 0, gmt: 0, n: 0, unit: r.unit }); x.book += r.book; x.gmt += r.gmt; x.n++; } return o; };
    for (const g of bk.groups) {
      const rows = agg(g.rows), cands = bom.filter(i => i.style == g.style && i.code == g.code), fail = (c, m) => { for (const k in rows) mk(g, null, rows[k], [{ c, m }], []); };
      if (!cands.length) { fail("Item name", `No BOM FACTORY line for style ${g.style} and item code ${g.code}`); continue; }
      const bc = cands[0].cols.find(c => norm(c) == norm(g.fg));
      if (!bc) { fail("Color", `Garment color ${g.fg} not in BOM for style ${g.style}`); continue; }
      const nm = norm(g.name).replace("ZIPPER", ""), rem = i => norm(remarkOf(i, dm)); let b = null;
      if (cands.length == 1) b = cands[0];
      else {
        b = cands.find(i => rem(i) && nm.includes(rem(i)));
        if (!b) { const stem = nm.replace(/\d+$/, ""); b = cands.find(i => rem(i).replace(/\d+$/, "") && stem.endsWith(rem(i).replace(/\d+$/, ""))); }
        if (!b) { // identify the BOM line by its sizes and garment quantities
          let best = 0, tie = false;
          for (const c of cands) {
            const ex = {}; exp.filter(e => e.style == g.style && norm(e.color) == norm(bc) && e.no == c.no).forEach(e => ex[e.sk] = e.gmt);
            let sc = 0; for (const k in rows) if (ex[k] !== undefined && ex[k] === rows[k].gmt) sc++;
            if (sc > best) { best = sc; b = c; tie = false; } else if (sc == best && sc > 0) tie = true;
          }
          if (tie || !best) b = null;
        }
      }
      if (!b) { fail("Item name", "Cannot tell which BOM line this booking line belongs to (item name does not match and quantities do not identify it)"); continue; }
      const key = `${g.style}|${norm(bc)}|${b.no}`, en = ents[key] || (ents[key] = { g, b, bc, groups: [], rows: {}, iss: [], nts: [] });
      en.groups.push(g);
      for (const [k, v] of Object.entries(rows)) { const x = en.rows[k] || (en.rows[k] = { size: v.size, book: 0, gmt: 0, n: 0, unit: v.unit }); x.book += v.book; x.gmt += v.gmt; x.n += v.n; if (!x.unit) x.unit = v.unit; }
      const r0 = remarkOf(b, dm); if (r0 && !nm.includes(norm(r0))) en.nts.push({ c: "Item name", m: `Item name "${g.name}" differs from BOM "${r0}"` });
      const cm = mp(b.cols, b.ic); if (cm && norm(cm[bc]) != norm(g.color)) en.iss.push({ c: "Item color", m: `Item color ${g.color} but BOM says ${cm[bc]}` });
      const d = norm(dm[g.code]), gd = norm(g.desc); if (gd && !(d.startsWith(gd) || gd.startsWith(d))) en.nts.push({ c: "Description", m: `Description "${g.desc}" differs from BOM "${dm[g.code]}"` });
      if (g.sub) { const sb = g.rows.reduce((a, r) => a + r.book, 0), sg = g.rows.reduce((a, r) => a + r.gmt, 0);
        if (g.sub.book !== sb || g.sub.gmt !== sg) en.iss.push({ c: "Booked", m: `Printed subtotal ${g.sub.book}/${g.sub.gmt} differs from the rows read ${sb}/${sg} - a row may be missing or misread` }); }
    }
    for (const en of Object.values(ents)) {
      if (en.groups.length > 1) en.iss.push({ c: "Item name", m: `This style/color/line is booked ${en.groups.length} times (SL ${en.groups.map(x => x.sl).join(", ")}) - quantities are added together` });
      const ex = exp.filter(e => e.style == en.g.style && norm(e.color) == norm(en.bc) && e.no == en.b.no); ex.forEach(e => used.add(e));
      const exk = {}; ex.forEach(e => exk[e.sk] = e);
      for (const k of new Set([...Object.keys(en.rows), ...Object.keys(exk)])) {
        const gi = [...en.iss], row = en.rows[k], e = exk[k];
        if (row && e && row.unit && row.unit != e.unit) gi.push({ c: "Unit", m: `Unit ${row.unit} but BOM unit is ${e.unit}` });
        mk(en.g, e, row, gi, en.nts);
      }
    }
    for (const e of exp) if (!used.has(e)) mk(null, e, null, [], []);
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

  const api = { norm, sk, readPdf, parseBom, parseBooking, readOrder, descMap, expand, createBooking, checkBooking, buildCheckWorkbook, cleanBom, audit, garmentQty };
  if (typeof module !== "undefined") module.exports = api; else root.Core = api;
})(typeof self !== "undefined" ? self : this);
