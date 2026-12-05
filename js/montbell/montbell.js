/* Montbell booking engine: PDF/XLSX parsing, booking creation, booking checking. Works in browser and Node. */
(function (root) {
  const norm = s => String(s == null ? "" : s).toUpperCase().replace(/[^A-Z0-9]/g, "");
  const sk = s => norm(s).replace(/CM$/, "");
  const M_TO_YD = 1.0936133;
  const num = x => { const t = String(x == null ? "" : x).replace(/,/g, "").trim(); return /^\d+(\.\d+)?$/.test(t) ? parseFloat(t) : null; };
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

  // ---- booking PDF reader: columns are found from the header WORDS, so layouts with different/missing columns work
  const UNITS = { PCS: "PCS", PC: "PCS", PIECE: "PCS", PIECES: "PCS", M: "M", MTR: "M", METER: "M", METERS: "M", METRE: "M", METRES: "M", YD: "YD", YDS: "YD", YARD: "YD", YARDS: "YD", ROLL: "ROLL", ROLLS: "ROLL", SET: "SET", SETS: "SET", KG: "KG", CONE: "CONE", CONES: "CONE" };
  const unitOf = s => UNITS[norm(s)] || "";
  const HDR = [["gmt", /GMTQTY|GARMENTQTY|GMTQUANTITY/], ["fg", /FGCOLOU?R|GARMENTCOLOU?R|GMTCOLOU?R/], ["code", /ITEMCODE|PDMDSM|MATERIALCODE|ARTICLE(NO|CODE)/], ["name", /ITEMNAME|MATERIALNAME/], ["color", /ITEMCOLOU?R|MATERIALCOLOU?R|SUPPLIERCOLOU?R|^COLOU?R$/], ["ccode", /COLOU?RCODE/],
    ["size", /ITEMSIZE|^SIZE$/], ["desc", /DESCRIPTION|MATERIALDESC/], ["style", /^STYLE(NO)?$/], ["po", /^PONO$|^PO$/], ["unit", /^UNIT$|^UOM$/], ["rem", /REMARK/], ["book", /BOOKQTY|^QTY$|^QUANTITY$|BOOKQUANTITY|ORDERQTY|PURCHASEQTY|REQQTY/], ["sl", /^SL$|^SLNO$|^SERIAL$|^SRNO$/]];
  const VAL = { sl: x => /^\d+$/.test(x), style: x => /^\d+$/.test(x), book: x => num(x) !== null, gmt: x => num(x) !== null, unit: x => !!unitOf(x) };
  const LABEL = { sl: "SL", po: "PO NO", style: "Style", fg: "Garment color", name: "Item name", code: "Item code", desc: "Description", color: "Item color", ccode: "Color code", size: "Item size", book: "Qty", gmt: "GMT qty", unit: "Unit", rem: "Remarks" };
  function headerCols(pg) {
    const lines = toLines(pg);
    const keyOf = txt => { const n = norm(txt); for (const [k, re] of HDR) if (re.test(n)) return k; return null; };
    const hdrKeys = l => { const ks = new Set(); let cur = ""; let px = null;
      for (const i of l.it) { if (px !== null && i.x - px < 7) cur += " " + i.s; else { if (cur) { const k = keyOf(cur); if (k) ks.add(k); } cur = i.s; } px = i.x + (i.w || 0); }
      if (cur) { const k = keyOf(cur); if (k) ks.add(k); } for (const i of l.it) { const k = keyOf(i.s); if (k) ks.add(k); } return ks; };
    const hl = lines.find(l => { const k = hdrKeys(l); return k.has("style") && k.size >= 4; });
    if (!hl) return null;
    const band = lines.filter(l => l.y >= hl.y - 12 && l.y <= hl.y + 14 && !(l.it.length > 3 && l.it.some(i => /^\d+$/.test(i.s)) && l !== hl && !hdrKeys(l).size));
    const phrases = [];
    for (const l of band) {
      let cur = null;
      for (const i of l.it) {
        if (cur && i.x - (cur.x1) < 7) { cur.s += " " + i.s; cur.x1 = i.x + (i.w || 0); }
        else { cur = { s: i.s, x0: i.x, x1: i.x + (i.w || 0), y: l.y }; phrases.push(cur); }
      }
    }
    const cl = [];
    for (const p of phrases.sort((a, b) => (a.x0 + a.x1) / 2 - (b.x0 + b.x1) / 2)) {
      const c = (p.x0 + p.x1) / 2, last = cl[cl.length - 1];
      if (last && Math.abs(last.c - c) <= 12) { last.ps.push(p); last.c = (last.c * (last.ps.length - 1) + c) / last.ps.length; } else cl.push({ c, ps: [p] });
    }
    const cols = [], seen = new Set();
    for (const k of cl) {
      const text = k.ps.sort((a, b) => a.y - b.y || a.x0 - b.x0).map(p => p.s).join(" "), n = norm(text);
      let key = null; for (const [kk, re] of HDR) if (re.test(n)) { key = kk; break; }
      if (!key || seen.has(key)) key = "x" + cols.length; else seen.add(key);
      cols.push({ k: key, c: k.c, text });
    }
    return { cols, bottom: Math.max(...band.map(l => l.y)) };
  }
  function assignCells(items, cols) {
    const cell = {};
    for (const i of items) {
      const c = i.x + (i.w || 0) / 2, order = [...cols].sort((a, b) => Math.abs(a.c - c) - Math.abs(b.c - c));
      const col = order.find(k => !VAL[k.k] || VAL[k.k](i.s)) || cols.find(k => k.k == "rem") || order[0];
      (cell[col.k] = cell[col.k] || []).push(i.s);
    }
    return cell;
  }
  function parseBooking(pages) {
    const groups = [], head = {}; let cur = null, H = null;
    const all = pages.map(p => p.map(i => i.s).join(" ")).join(" ");
    head.po = (all.match(/\b(STX-[\w-]+)/) || all.match(/PO REF#\s*:?\s*([A-Z]{2,}-\S+)/) || [])[1] || "";
    head.book = (all.match(/Book No\s*:\s*(\d+)/) || [])[1] || "";
    for (const pg of pages) {
      const h = headerCols(pg); if (h) { H = h; if (!head.columns) head.columns = h.cols.map(c => c.text); } if (!H) continue;
      const bottom = h ? h.bottom + 3 : -1, fi = pg.filter(i => /^(POWERED|Term &|Term\s)/i.test(i.s)), foot = fi.length ? Math.min(...fi.map(i => i.y)) - 3 : 1e9;
      const cols = H.cols, hasSize = cols.some(c => c.k == "size"); let live = !!h;
      for (const l of toLines(pg)) {
        if (l.y <= bottom || l.y >= foot) continue;
        const cell = assignCells(l.it, cols), t = k => (cell[k] || []).join(" ").trim();
        if (!live) { if (/^\d+$/.test(t("style")) && (!cols.some(c => c.k == "sl") || /^\d+$/.test(t("sl")))) live = true; else continue; } // page without its own header: ignore text above the first booking line
        if (l.it.some(i => /^SUB\s*TOTAL/i.test(i.s))) { if (cur) cur.sub = { book: num(t("book")), gmt: num(t("gmt")) }; continue; }
        if (l.it.some(i => /^TOTAL\b/i.test(i.s))) { head.total = String(num(t("book")) == null ? "" : num(t("book"))); continue; }
        let start = false;
        if (/^\d+$/.test(t("style")) && (!cols.some(c => c.k == "sl") || /^\d+$/.test(t("sl")))) {
          cur = { sl: +t("sl"), style: t("style"), fg: t("fg"), name: t("name"), code: t("code"), desc: t("desc"), color: t("color"), rows: [], sub: null }; groups.push(cur); start = true;
        } else if (cur && t("name")) cur.name += " " + t("name");
        const sz = t("size"), bq = num(t("book")), gq = num(t("gmt"));
        if (cur && bq !== null && (sz !== "" || start || !hasSize)) cur.rows.push({ size: sz, book: bq, gmt: gq, unit: unitOf(t("unit")) || t("unit").toUpperCase() });
      }
    }
    const miss = ["style", "code", "color", "book"].filter(k => !H || !H.cols.some(c => c.k == k));
    if (!H || miss.length) throw new Error("Booking PDF: could not find the column(s) " + (H ? miss.map(k => LABEL[k]).join(", ") : "header row") + ". Detected headers: " + (head.columns || []).join(" | "));
    head.hasFg = H.cols.some(c => c.k == "fg"); head.hasGmt = H.cols.some(c => c.k == "gmt");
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
  function expand(bom, od, code, basis, styles, uf) {
    const dm = descMap(bom), out = [];
    for (const it of bom) {
      if (it.code != code || (styles && !styles.has(it.style))) continue;
      const cm = mp(it.cols, it.ic), sm = mp(it.sizes, it.vals); if (!cm || !sm) continue;
      const [u, f] = (uf || uinfo)(code, it.unit);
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
  const step = (e, P) => (String(e.code).startsWith("6") || e.unit == "YD" ? P.ry : P.r);
  const roundUp = (x, s) => Math.ceil(x / s - 1e-9) * s;

  function createBooking(bom, od, code, basis, P) {
    return expand(bom, od, code, basis, null).map(e => ({ Style: e.style, Color: e.color, "Item name": e.name, "Item code": e.code, Description: e.desc, "Item color": e.itemColor, Size: e.size, Unit: e.unit, "GMT qty": e.gmt, Required: Math.round(e.required * 100) / 100, "Book qty": roundUp(e.required, step(e, P)), _gk: e.gk }));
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

  const convUnit = (bomU, bkU) => !bkU || bkU == bomU ? [bomU, 1] : bomU == "M" && bkU == "YD" ? ["YD", M_TO_YD] : bomU == "YD" && bkU == "M" ? ["M", 1 / M_TO_YD] : [bomU, 1];

  function checkBooking(bom, od, bk, P) {
    const dm = descMap(bom), styles = new Set(bk.groups.map(g => g.style)), codes = [...new Set(bk.groups.map(g => g.code))], hasFg = bk.groups.some(g => g.fg);
    const bu = {}; for (const g of bk.groups) { const u = unitOf((g.rows.find(r => r.unit) || {}).unit || ""); if (u && !bu[g.code]) bu[g.code] = u; }
    const uf = (code, u) => convUnit(u, bu[code]);
    const exp = []; for (const c of codes) exp.push(...expand(bom, od, c, "1", styles, uf));
    const res = [], ents = {}, covered = new Set();
    const mk = (g, e, row, iss, nts, colorLabel) => {
      const booked = row ? row.book : 0, req = e ? e.required : 0, f = [...iss];
      const min = e ? Math.ceil(req - 1e-9) - P.t : 0, max = e ? roundUp(req, step(e, P)) * (1 + P.s) : 0;
      if (!e) { if (!f.length) f.push({ c: "Size", m: "Size not in BOM/order for this style and color" }); }
      else if (!row) f.push({ c: "Booked", m: "Not booked" });
      else {
        if (booked < min) f.push({ c: "Booked", m: `Short by ${Math.round((min - booked) * 100) / 100}` });
        if (booked > max + 1e-9) f.push({ c: "Booked", m: `Over limit (max ${Math.floor(max)})` });
        if (row.gmt !== null && row.gmt !== undefined && row.gmt !== e.gmt) f.push({ c: "GMT qty", m: `GMT qty ${row.gmt} but order says ${e.gmt}` });
      }
      if (row && row.n > 1) f.push({ c: "Size", m: `Duplicate rows for size (${row.n})` });
      const msgs = [...f.map(x => x.m), ...nts.map(x => "Note: " + x.m)];
      res.push({ Style: g ? g.style : e.style, Color: colorLabel || (g && g.fg) || (e ? e.color : ""), "Item name": g ? g.name : e.name, Description: g ? g.desc : e.desc, "Item code": g ? g.code : e.code, "Item color": g ? g.color : e.itemColor, Size: row ? row.size : e.size, Unit: e ? e.unit : (row ? row.unit : ""), "GMT qty": row && row.gmt !== null ? row.gmt : "", "GMT per order": e ? e.gmt : "", Booked: booked, Required: e ? Math.round(req * 100) / 100 : 0, Min: e ? min : "", Max: e ? Math.floor(max) : "", Status: f.length ? "FAIL" : "PASS", Issues: [...new Set(msgs)].join("; "), _bad: [...new Set(f.map(x => x.c))], _note: [...new Set(nts.map(x => x.c))] });
    };
    const agg = rs => { const o = {}; for (const r of rs) { const k = sk(r.size), x = o[k] || (o[k] = { size: r.size, book: 0, gmt: null, n: 0, unit: r.unit }); x.book += r.book; if (r.gmt !== null && r.gmt !== undefined) x.gmt = (x.gmt || 0) + r.gmt; x.n++; } return o; };
    // BOM garment colours a booking line covers on a given BOM line: by garment colour if the booking has one, else by item colour
    const scopeOf = (b, g) => { const cm = mp(b.cols, b.ic); return b.cols.filter(c => g.fg ? norm(c) == norm(g.fg) : cm && norm(cm[c]) == norm(g.color)); };
    const exOf = (b, g, sc) => exp.filter(e => e.style == g.style && e.no == b.no && sc.some(c => norm(c) == norm(e.color)));
    const sumReq = ex => ex.reduce((a, e) => a + e.required, 0);
    const failG = (g, c, m) => { const r = agg(g.rows); for (const k in r) mk(g, null, r[k], [{ c, m }], []); };
    const pend = [], chosen = [];
    for (const g of bk.groups) {
      const cands = bom.filter(i => i.style == g.style && i.code == g.code);
      if (!cands.length) { failG(g, "Item name", `No BOM FACTORY line for style ${g.style} and item code ${g.code}`); continue; }
      if (g.fg && !cands[0].cols.some(c => norm(c) == norm(g.fg))) { failG(g, "Color", `Garment color ${g.fg} not in BOM for style ${g.style}`); continue; }
      const nar = cands.filter(b => scopeOf(b, g).length);
      if (!nar.length) { const have = [...new Set(cands.flatMap(b => (mp(b.cols, b.ic) ? Object.values(mp(b.cols, b.ic)) : [])))].join(", "); failG(g, "Item color", `Item color ${g.color} not in BOM for style ${g.style} (BOM has: ${have || "none"})`); continue; }
      const nm = norm(g.name).replace("ZIPPER", ""), rem = i => norm(remarkOf(i, dm)); let b = null, viaStem = false;
      if (nar.length == 1) b = nar[0];
      else {
        b = nar.find(i => rem(i) && nm.includes(rem(i)));
        if (!b) { const stem = nm.replace(/\d+$/, ""); b = nar.find(i => rem(i).replace(/\d+$/, "") && stem && stem.endsWith(rem(i).replace(/\d+$/, ""))); viaStem = !!b; }
      }
      if (b) chosen.push({ g, b, viaStem }); else pend.push({ g, nar });
    }
    // booking lines whose BOM line cannot be told from the name: assign by closest quantity, one booking line per BOM line
    const taken = new Set(chosen.map(x => `${x.g.style}|${x.b.no}|${norm(x.g.fg || x.g.color)}`)), pairs = [];
    for (const p of pend) { const tot = p.g.rows.reduce((a, r) => a + r.book, 0); for (const b of p.nar) { const req = sumReq(exOf(b, p.g, scopeOf(b, p.g))); pairs.push({ p, b, d: req > 0 ? Math.abs(tot - req) / req : Infinity }); } }
    pairs.sort((x, y) => x.d - y.d); const done = new Set();
    for (const { p, b, d } of pairs) { const k = `${p.g.style}|${b.no}|${norm(p.g.fg || p.g.color)}`; if (done.has(p) || taken.has(k) || d === Infinity) continue; done.add(p); taken.add(k); chosen.push({ g: p.g, b, viaStem: false }); }
    for (const p of pend) if (!done.has(p)) failG(p.g, "Item name", "Cannot tell which BOM line this booking line belongs to (item name does not match and quantities do not identify it)");
    for (const { g, b, viaStem } of chosen) {
      const sc = scopeOf(b, g), key = `${g.style}|${b.no}|${norm(g.fg || g.color)}`, en = ents[key] || (ents[key] = { g, b, sc, groups: [], rows: {}, iss: [], nts: [] });
      en.groups.push(g);
      for (const [k, v] of Object.entries(agg(g.rows))) { const x = en.rows[k] || (en.rows[k] = { size: v.size, book: 0, gmt: null, n: 0, unit: v.unit }); x.book += v.book; if (v.gmt !== null) x.gmt = (x.gmt || 0) + v.gmt; x.n += v.n; if (!x.unit) x.unit = v.unit; }
      if (viaStem) en.nts.push({ c: "Item name", m: `Item name "${g.name}" differs from BOM "${remarkOf(b, dm)}"` });
      const cm = mp(b.cols, b.ic); if (g.fg && cm && sc[0] && norm(cm[sc[0]]) != norm(g.color)) en.iss.push({ c: "Item color", m: `Item color ${g.color} but BOM says ${cm[sc[0]]}` });
      const d = norm(dm[g.code]), gd = norm(g.desc); if (gd && !(d.startsWith(gd) || gd.startsWith(d))) en.nts.push({ c: "Description", m: `Description "${g.desc}" differs from BOM "${dm[g.code]}"` });
      if (g.sub) { const sb = g.rows.reduce((a, r) => a + r.book, 0);
        if (g.sub.book !== null && g.sub.book !== sb) en.iss.push({ c: "Booked", m: `Printed subtotal ${g.sub.book} differs from the rows read ${sb} - a row may be missing or misread` }); }
    }
    for (const en of Object.values(ents)) {
      if (en.groups.length > 1) en.iss.push({ c: "Item name", m: `This style/color/line is booked ${en.groups.length} times (SL ${en.groups.map(x => x.sl).join(", ")}) - quantities are added together` });
      const ex = exOf(en.b, en.g, en.sc); covered.add(`${en.g.style}|${en.b.no}|${norm(en.g.fg || en.g.color)}`);
      const exk = {}; for (const e of ex) { const x = exk[e.sk] || (exk[e.sk] = { ...e, required: 0, gmt: 0 }); x.required += e.required; x.gmt += e.gmt; }
      const label = en.g.fg || en.sc.join("+");
      for (const k of new Set([...Object.keys(en.rows), ...Object.keys(exk)])) {
        const gi = [...en.iss], row = en.rows[k], e = exk[k];
        if (row && e && row.unit && row.unit != e.unit) gi.push({ c: "Unit", m: `Unit ${row.unit} but BOM unit is ${e.unit}` });
        mk(en.g, e, row, gi, en.nts, label);
      }
    }
    // BOM requirements that no booking line covers
    const miss = {};
    for (const e of exp) {
      const sc = hasFg ? e.color : e.itemColor, ck = `${e.style}|${e.no}|${norm(sc)}`; if (covered.has(ck)) continue;
      const k = `${ck}|${e.sk}`, x = miss[k] || (miss[k] = { ...e, required: 0, gmt: 0, _c: new Set() }); x.required += e.required; x.gmt += e.gmt; x._c.add(e.color);
    }
    for (const x of Object.values(miss)) mk(null, x, null, [], [], hasFg ? "" : [...x._c].join("+"));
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

  const api = { norm, sk, readPdf, parseBom, parseBooking, readOrder, descMap, expand, createBooking, checkBooking, buildCheckWorkbook, cleanBom, audit, garmentQty, unitOf };
  if (typeof module !== "undefined") module.exports = api; else root.Montbell = api;
})(typeof self !== "undefined" ? self : this);
