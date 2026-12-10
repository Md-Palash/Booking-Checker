/* Berne booking checker: ERP booking (Excel) x tech packs x PO x consumption file. Needs berne.js. */
(function (root) {
  const B = typeof module !== 'undefined' ? require('./berne.js') : root.Berne;
  const { nk, normSize, colorFor, lineKind, inches, itemName, chartLength, matchOrders, bySize, zipSizes, lengthFor, parseLen, fmtIn } = B;
  const str = v => String(v == null ? '' : v).replace(/ /g, ' ').replace(/\s+/g, ' ').trim();
  const num = v => { const t = str(v).replace(/,/g, ''); return /^-?\d+(\.\d+)?$/.test(t) ? +t : null; };
  const r2 = n => Math.round(n * 100) / 100;
  const uniq = a => [...new Set(a)];
  const sum = (a, f) => a.reduce((t, x) => t + f(x), 0);

  /* ---------- .xlsx reader (no external library; ignores styling, so odd ERP styles do not matter) ---------- */
  async function readXlsx(bytes) {
    const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), dec = new TextDecoder();
    let e = bytes.length - 22;
    while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
    if (e < 0) throw new Error('not a valid .xlsx file');
    const files = {};
    for (let p = v.getUint32(e + 16, true), i = 0; i < v.getUint16(e + 10, true); i++) {
      const method = v.getUint16(p + 10, true), size = v.getUint32(p + 20, true), n = v.getUint16(p + 28, true), off = v.getUint32(p + 42, true);
      const name = dec.decode(bytes.subarray(p + 46, p + 46 + n));
      const start = off + 30 + v.getUint16(off + 26, true) + v.getUint16(off + 28, true);
      files[name.replace(/^\//, '')] = { method, data: bytes.subarray(start, start + size) };
      p += 46 + n + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
    }
    const text = async name => {
      const f = files[name]; if (!f) return '';
      if (f.method === 0) return dec.decode(f.data);
      return new Response(new Blob([f.data]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text();
    };
    const unx = s => s.replace(/&(#x?[0-9a-f]+|\w+);/gi, (m, c) => c[0] === '#' ? String.fromCodePoint(c[1] === 'x' ? parseInt(c.slice(2), 16) : +c.slice(1)) : ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" })[c] || m);
    const T = x => unx([...x.replace(/<(?:\w+:)?rPh[\s\S]*?<\/(?:\w+:)?rPh>/g, '').matchAll(/<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/g)].map(m => m[1]).join(''));
    const shared = [...(await text('xl/sharedStrings.xml')).matchAll(/<(?:\w+:)?si>([\s\S]*?)<\/(?:\w+:)?si>/g)].map(m => T(m[1]));
    const attr = (s, a) => (s.match(new RegExp(`\\b${a}="([^"]*)"`)) || [])[1];
    const rels = {};
    for (const m of (await text('xl/_rels/workbook.xml.rels')).matchAll(/<Relationship\b[^>]*>/g)) rels[attr(m[0], 'Id')] = attr(m[0], 'Target');
    const sheets = [];
    for (const m of (await text('xl/workbook.xml')).matchAll(/<(?:\w+:)?sheet\b[^>]*>/g)) {
      let t = rels[attr(m[0], 'r:id')]; if (!t) continue;
      t = t.startsWith('/') ? t.slice(1) : 'xl/' + t;
      const rows = [];
      let rn = 0;
      for (const rm of (await text(t)).matchAll(/<(?:\w+:)?row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g)) {
        rn = +(attr(rm[1], 'r') || rn + 1);
        const row = []; let cn = 0;
        for (const cm of (rm[2] || '').matchAll(/<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g)) {
          const ref = attr(cm[1], 'r');
          if (ref) cn = [...ref.replace(/\d+/g, '')].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1;
          const type = attr(cm[1], 't'), body = cm[2] || '', raw = (body.match(/<(?:\w+:)?v>([\s\S]*?)<\/(?:\w+:)?v>/) || [])[1];
          row[cn] = type === 's' ? shared[+raw] : type === 'inlineStr' ? T(body) : raw === undefined ? '' : unx(raw);
          cn++;
        }
        rows[rn - 1] = Array.from(row, x => x === undefined ? '' : x);
      }
      sheets.push({ name: unx(attr(m[0], 'name') || ''), rows: Array.from(rows, x => x || []) });
    }
    return sheets;
  }

  /* ---------- ERP booking reader: columns are found by their heading words ---------- */
  const BK_COLS = [
    ['sl', /^SL(NO)?$/], ['po', /^(BUYER)?PO(NO|NUMBER)?$/], ['style', /^STYLE(NO)?$/], ['gmt', /^(FG|GMT|GARMENT)COLOU?R$/],
    ['name', /^(ITEMNAME|THREADDESCRIPTION|MATERIALNAME)$/], ['code', /^(PDMDSM)?(ITEM|MATERIAL)CODE$/], ['ccode', /^(ITEMC(OLOU?R)?CODE|COLOU?RCODE|SHADE)$/],
    ['desc', /^(ITEM|MATERIAL)?DESCRIPTION$/], ['color', /^(ITEM|MATERIAL)COLOU?R$/], ['sizeUnit', /^ITEMSIZEUNIT$/], ['size', /^(ITEM)?SIZE$/],
    ['gmtQty', /^(GMT|GARMENT)(QTY|QUANTITY)$/], ['qty', /^(BOOK(ING)?)?(QTY|QUANTITY)$/], ['unit', /^(UNIT|UOM)$/], ['rem', /^REMARKS?$/]];
  const unitOf = s => { const t = nk(s); return /^(PCS?|PIECES?)$/.test(t) ? 'Pcs' : /^(YDS?|YARDS?)$/.test(t) ? 'Yd' : /^(M|MTRS?|METERS?|METRES?)$/.test(t) ? 'Mtr' : /^CONES?$/.test(t) ? 'Cone' : /^SETS?$/.test(t) ? 'Set' : /^(INCH|INCHES|IN)$/.test(t) ? 'Inch' : /^CM$/.test(t) ? 'Cm' : str(s); };

  function parseBooking(sheets, file) {
    for (const sh of sheets) {
      let H = -1, C = null;
      for (let r = 0; r < Math.min(sh.rows.length, 60); r++) {
        const c = {};
        sh.rows[r].forEach((v, i) => { const hit = BK_COLS.find(([k, re]) => !(k in c) && re.test(nk(v))); if (hit) c[hit[0]] = i; });
        if ('style' in c && 'qty' in c && ('name' in c || 'desc' in c)) { H = r; C = c; break; }
      }
      if (H < 0) continue;
      const bk = { file, lines: [], warnings: [], columns: sh.rows[H].map(str).filter(Boolean), isThread: /THREAD/.test(nk(sh.rows[H].join(' '))), total: null, totalGmt: null };
      const head = sh.rows.slice(0, H).flat().map(str);
      const label = re => { for (const t of head) { const m = t.match(re); if (m) return str(m[1]).replace(/^null$/i, ''); } return ''; };
      bk.ref = label(/^PO REF\s*:\s*(.*)$/i) || file; bk.supplier = label(/^TO\s*:\s*(.*)$/i); bk.bookNo = label(/^Book No\s*:\s*(.*)$/i);
      bk.revise = label(/^Revise No\s*:\s*(.*)$/i); bk.delivery = label(/^Delivery Date\s*:\s*(.*)$/i);
      let prev = null, block = [], stopped = false;
      for (let r = H + 1; r < sh.rows.length && !stopped; r++) {
        const row = sh.rows[r], cells = row.map(str);
        if (cells.some(t => /^term\b/i.test(t))) break;
        const totalCell = cells.find(t => /^(sub\s*|grand\s*)?total\s*:?$/i.test(t));
        if (totalCell) {
          const nums = cells.map(num).filter(v => v !== null), isSub = /^sub/i.test(totalCell);
          const q = nums[0] ?? null, g = 'gmtQty' in C ? nums[1] ?? null : null;
          if (isSub) {
            const s = sum(block, l => l.qty);
            if (q !== null && Math.abs(q - s) > 0.001) bk.warnings.push(`Row ${r + 1}: printed sub total ${q} differs from the lines above (${r2(s)}).`);
            const gs = sum(block, l => l.gmtQty || 0);
            if (g !== null && Math.abs(g - gs) > 0.001) bk.warnings.push(`Row ${r + 1}: printed GMT sub total ${g} differs from the lines above (${gs}).`);
            block = []; prev = null;
          } else { bk.total = q; bk.totalGmt = g; stopped = true; }
          continue;
        }
        const get = k => k in C ? str(row[C[k]]) : '';
        const qty = num(get('qty'));
        if (qty === null) {
          if (get('name') || get('code') || get('size')) bk.warnings.push(`Row ${r + 1}: has an item but no quantity.`);
          continue;
        }
        const l = {}; for (const [k] of BK_COLS) l[k] = get(k);
        l.row = r + 1; l.qty = qty; l.gmtQty = num(get('gmtQty'));
        if (prev) {
          const continuation = !l.name && !l.code && !l.desc;
          for (const k of continuation ? ['sl', 'po', 'style', 'gmt', 'name', 'code', 'desc', 'color', 'ccode', 'unit'] : ['sl', 'po', 'style']) if (!l[k]) l[k] = prev[k];
        }
        l.unit = l.unit ? unitOf(l.unit) : bk.isThread ? 'Cone' : '';
        bk.lines.push(l); block.push(l); prev = l;
      }
      if (!bk.lines.length) continue;
      const s = r2(sum(bk.lines, l => l.qty));
      if (bk.total !== null && Math.abs(bk.total - s) > 0.001) bk.warnings.push(`Printed total ${bk.total} differs from the lines read (${s}).`);
      bk.sum = s;
      return bk;
    }
    throw new Error('no booking table found. A heading row with "Style", "Quantity" and "Item Name" (or "Thread Description") is needed');
  }

  /* ---------- consumption file ---------- */
  const CONS_COLS = [['style', /^STYLE(NO|CODE)?$/], ['line', /^BOMLINE(NO)?$/], ['code', /^(ITEM|MATERIAL)CODE$/], ['name', /^(ITEM|MATERIAL)(NAME|DESCRIPTION)$|^ITEM$|^DESCRIPTION$/],
    ['gmt', /^(FG|GMT|GARMENT)COLOU?R$/], ['color', /^(ITEM|MATERIAL)COLOU?RS?$/], ['per', /^CONSUMPTION(PERGARMENT|PERGMT|GMT|PERPC|PERPCS)?$|^CONS(PERGMT|GMT)?$/],
    ['unit', /^(CONSUMPTION)?(UNIT|UOM)$/], ['waste', /^WASTAGE|^WASTE/]];
  /* ERP "Booking Consumption Report": one file per style + garment color. A small block (Buyer, Style, Season, PO, Color ...)
     is followed by a table with Item Code, Cut.Width, Consump (Pc), Cons.+Wast.(Pc), UoM, Wastage % ...
     The booked consumption is Cons.+Wast.(Pc): wastage is already in it, so wastage is not added again. */
  function parseErpConsumption(sh, file, rows, warnings) {
    let H = null, B = null, hits = 0;
    sh.rows.forEach((row, r) => {
      const keys = row.map(v => nk(v));
      if (!H && keys.includes('STYLE') && keys.includes('COLOR') && (keys.includes('BUYER') || keys.includes('SEASON'))) { B = { r, keys }; return; }
      if (B && B.r === r - 1 && !H) { const g = k => str(row[B.keys.indexOf(k)]); B.style = g('STYLE'); B.gmt = g('COLOR'); B.po = g('PO/BUYDATE') || g('PO'); B.rev = g('REVISE'); return; }
      if (!H) {
        const c = {}; keys.forEach((k, i) => { if (/^ITEMCODE$/.test(k)) c.code = i; else if (/^(ITEM|FABRIC)$|^ITEMNAME$/.test(k) && !('name' in c)) c.name = i; else if (/^ITEMCOLOU?R$/.test(k)) c.color = i; else if (/^FABRICDES/.test(k)) c.desc = i; else if (/^CONS(UMP)?\+?WAST/.test(k.replace(/[^A-Z+]/g, ''))) c.tot = i; else if (/^CONSUMP(\(PC\)|PC)$/.test(k.replace(/[^A-Z()+]/g, ''))) c.base = i; else if (/^UOM$/.test(k)) c.unit = i; else if (/^WASTAGE/.test(k)) c.waste = i; else if (/^CUT/.test(k)) c.cut = i; else if (/^PLACEMENT$/.test(k)) c.place = i; });
        if ('code' in c && ('tot' in c || 'base' in c) && 'unit' in c) H = c;
        return;
      }
      const get = k => k in H ? str(row[H[k]]) : '', code = get('code');
      if (!code) return;                                          // part headings ("SINGLE Part"), blank lines, totals
      const where = `${file} row ${r + 1}`, tot = num(get('tot')), base = num(get('base')), w = num(get('waste').replace('%', '')) || 0;
      const per = tot > 0 ? tot : base > 0 ? base * (1 + w / 100) : null;
      if (per === null) { warnings.push(`${where}: item ${code} has no consumption in the report - ignored.`); return; }
      if (!B || !B.style) { warnings.push(`${where}: the report has no Style / Color block - ignored.`); return; }
      hits++;
      rows.push({ style: nk(B.style), code: nk(code), name: get('desc') || get('name'), line: null, gmt: nk(B.gmt), color: get('color'), per, unit: unitOf(get('unit')), waste: 0, wasteIncl: w, cut: num(get('cut')), erp: true, po: B.po, where, used: false });
    });
    return hits;
  }
  function parseConsumption(sheets, file) {
    const rows = [], warnings = [], lengths = new Map();
    for (const sh of sheets) {
      if (parseErpConsumption(sh, file, rows, warnings)) continue;
      let C = null, Z = null;
      sh.rows.forEach((row, r) => {
        const z = {};
        row.forEach((v, i) => { const k = nk(v); if (/^STYLE(NO|CODE)?$/.test(k)) z.style = i; else if (/^BOMLINE(NO)?$/.test(k)) z.line = i; else if (/^(GARMENT)?SIZE(KEY)?$/.test(k)) z.size = i; else if (/^(ACTUAL|NEW|CORRECTED)ZIPPERLENGTH$|^ACTUALLENGTH$/.test(k)) z.len = i; });
        if ('style' in z && 'size' in z && 'len' in z) { Z = z; C = null; return; }
        if (Z) {
          const style = str(row[Z.style]), size = str(row[Z.size]), t = str(row[Z.len]);
          if (!t) return;
          const v = parseLen(t), where = `${file} row ${r + 1}`;
          if (!style || !size) { warnings.push(`${where}: style and size are needed for a zipper length - ignored.`); return; }
          if (v === null) { warnings.push(`${where}: zipper length "${t}" is not a length (write 7 or 6 1/2) - ignored.`); return; }
          const k = `${nk(style)}|${('line' in Z && num(str(row[Z.line]))) || ''}|${nk(size.replace(/^WAIST/i, 'W'))}`;
          lengths.set(k, v); return;
        }
        const c = {};
        row.forEach((v, i) => { const hit = CONS_COLS.find(([k, re]) => !(k in c) && re.test(nk(v))); if (hit) c[hit[0]] = i; });
        if ('style' in c && 'per' in c && ('code' in c || 'name' in c)) { C = c; return; }
        if (!C) return;
        const get = k => k in C ? str(row[C[k]]) : '';
        if (!get('per')) return;
        const per = num(get('per')), style = get('style'), where = `${file} row ${r + 1}`;
        if (per === null || !(per > 0)) { warnings.push(`${where}: consumption "${get('per')}" is not a number - ignored.`); return; }
        if (!style || (!get('code') && !get('name'))) { warnings.push(`${where}: style and item code (or item name) are needed - ignored.`); return; }
        if (!get('unit')) { warnings.push(`${where}: unit is missing - ignored.`); return; }
        rows.push({ style: nk(style), code: nk(get('code')), name: get('name'), line: num(get('line')), gmt: nk(get('gmt')), color: get('color'), per, unit: unitOf(get('unit')), waste: num(get('waste').replace('%', '')) || 0, where, used: false });
      });
    }
    if (!rows.length && !lengths.size && !warnings.length) warnings.push(`${file}: no consumption rows found. Needed headings: Style, Item code, Consumption, Unit.`);
    return { rows, warnings, lengths };
  }

  /* ---------- helpers ---------- */
  const normColor = c => nk(str(c).replace(/\([^)]*\)/g, '')).replace(/GREY/g, 'GRAY');
  const anyColor = c => !c || /^SEE(PICTURE|ARTWORK)/.test(c);
  const colorEq = (a, b) => { a = normColor(a); b = normColor(b); return anyColor(a) || anyColor(b) || a === b; };
  const words = t => (str(t).toUpperCase().match(/[A-Z]{3,}/g) || []).map(w => w.replace(/S$/, '')).filter(w => !['ZIPPER', 'THE', 'AND', 'INCH', 'GENERIC', 'SEAM'].includes(w));
  const toInches = t => { const m = str(t).match(/(\d+)\s*\/\s*(\d+)|(\d+(?:\.\d+)?)(?:\s+(\d+)\/(\d+))?/); return !m ? null : m[1] ? +m[1] / +m[2] : +m[3] + (m[4] ? +m[4] / +m[5] : 0); };
  // last length written in a description, e.g. 'CORD, 1/16", ELASTIC 46"' -> 46
  const dimension = t => { const all = [...str(t).matchAll(/(\d+\s+\d+\/\d+|\d+\/\d+|\d+(?:\.\d+)?)\s*(?:"|''|”|inch|in\b)/gi)]; return all.length ? toInches(all[all.length - 1][1]) : null; };
  const measureOf = l => { const m = l.measure.match(/(\d+(?:\.\d+)?)\s*@\s*(.+)$/); return m ? { count: +m[1], len: inches(m[2]), text: m[2] } : null; };
  const locationCount = l => sum([...l.locations.matchAll(/\((\d+)\)/g)], m => +m[1]);
  const isThread = l => /^thread/i.test(l.product);
  const texOf = t => (str(t).match(/TEX\s*(\d+)/i) || [])[1] || '';
  const zipNo = t => (str(t).match(/BAZ-?\s*(\d+)/i) || [])[1] || '';
  const PER_M = { Mtr: 1, Yd: 0.9144, Inch: 0.0254, Cm: 0.01 };
  const convert = (v, from, to) => from === to ? v : PER_M[from] && PER_M[to] ? v * PER_M[from] / PER_M[to] : from === 'Pcs' && to === 'Set' || from === 'Set' && to === 'Pcs' ? v : null;
  const packKind = bl => /CARTON\s*STICKER/i.test(bl.name) ? 'sticker' : /\bCARTON\b/i.test(bl.name) ? 'carton' : /BLISTER/i.test(bl.name) ? 'blister' : '';

  // the key under which a BOM line and booking lines of the same material meet
  const familyOf = l => isThread(l) && texOf(l.product + ' ' + l.matdesc) ? 'TEX' + texOf(l.product + ' ' + l.matdesc) : zipNo(itemName(l)) ? 'BAZ' + zipNo(itemName(l)) : nk(l.code);

  /* ---------- matching a booking line to the PO colorway ---------- */
  function findColorway(bl, styles, matched) {
    const tokens = uniq(matched.map(p => p.token)), cell = str(bl.style).toUpperCase().split(/\s+/).map(nk).filter(Boolean);
    let token = [...cell].reverse().find(w => tokens.includes(w));
    const st = token ? matched.find(p => p.token === token).style : styles.find(s => cell.includes(nk(s.code)));
    if (!st) return { error: `No tech pack uploaded for style "${bl.style}"` };
    const titles = t => uniq(st.bom.flatMap(l => l.colors).filter(c => nk(st.cwCode(c.title)) === t).map(c => c.title));
    const gmtFits = t => !bl.gmt || titles(t).some(x => normColor(x).includes(normColor(bl.gmt)) || nk(x).replace(/GREY/g, 'GRAY').includes(normColor(bl.gmt)));
    if (!token) {
      const mine = tokens.filter(t => matched.some(p => p.token === t && p.style === st)), fit = mine.filter(gmtFits);
      token = fit.length === 1 ? fit[0] : mine.length === 1 ? mine[0] : '';
      if (!token) return { st, error: mine.length ? `Cannot tell the colorway of ${st.code} from garment color "${bl.gmt}" (PO has ${mine.join(', ')})` : `${st.code} is not on the uploaded PO` };
    }
    return { st, token, title: titles(token)[0] || '', gmtWrong: !gmtFits(token) };
  }

  /* which BOM lines can this booking line be for? */
  function candidates(bl, cw) {
    const used = cw.st.bom.map(l => ({ l, c: colorFor(cw.st, l, { token: cw.token }) })).filter(x => x.c);
    const text = `${bl.name} ${bl.desc}`, tex = texOf(text);
    let list, family;
    if (bl.unit === 'Cone' && tex) { list = used.filter(x => isThread(x.l) && texOf(x.l.product + ' ' + x.l.matdesc) === tex); family = 'TEX' + tex; }
    else if (zipNo(bl.code)) { const z = zipNo(bl.code); list = used.filter(x => zipNo(itemName(x.l)) === z); family = 'BAZ' + z; }
    else if (bl.code) { list = used.filter(x => nk(x.l.code) === nk(bl.code)); family = nk(bl.code); }
    else { list = []; family = nk(bl.name); }
    if (!list.length) {
      const noun = words(bl.name).pop();
      const near = noun ? used.filter(x => words(x.l.product).includes(noun)).slice(0, 3).map(x => `${x.l.code} ${itemName(x.l).slice(0, 50)}`) : [];
      const what = bl.unit === 'Cone' ? `Thread Tex ${tex || '?'}` : `Item code ${bl.code || '(blank)'}`;
      return { family, list, error: `${what} is not in the ${cw.st.code} tech pack for ${cw.token}` + (near.length ? `. Tech pack has: ${near.join(' | ')}` : '') };
    }
    let colorWrong = '';
    if (bl.unit !== 'Cone') {
      const same = list.filter(x => colorEq(bl.color, x.c.color));
      if (same.length) list = same; else colorWrong = `Item color "${bl.color}" - tech pack says "${uniq(list.map(x => x.c.color)).join(' / ')}"`;
      if (list.length > 1) {
        const w = words(text), score = x => words(x.l.locations).filter(t => w.includes(t)).length / Math.max(1, words(x.l.locations).length);
        const best = Math.max(...list.map(score)); if (best > 0) list = list.filter(x => score(x) === best);
      }
      if (list.length > 1) {
        const d = zipNo(bl.code) ? toInches(bl.size) : dimension(bl.desc);
        const fit = d === null ? [] : list.filter(x => { const m = measureOf(x.l); return m && m.len !== null && Math.abs(m.len - d) <= (zipNo(bl.code) ? 0.01 : 1.01); });
        if (fit.length) { const near = Math.min(...fit.map(x => Math.abs(measureOf(x.l).len - d))); list = fit.filter(x => Math.abs(measureOf(x.l).len - d) === near); }
      }
    }
    return { family, list, colorWrong };
  }

  /* consumption of one BOM line: file first, then tech pack */
  function fileRows(cons, cw, family, blName) {
    return cons.rows.filter(r => (r.style === nk(cw.st.code) || r.style === cw.token) && (!r.gmt || nk(cw.title).includes(r.gmt) || cw.token === r.gmt) &&
      (r.code ? r.code === family || 'BAZ' + zipNo(r.name || r.code) === family || r.code === nk(blName) || cw.st.bom.some(l => nk(l.code) === r.code && familyOf(l) === family) : texOf(r.name) ? 'TEX' + texOf(r.name) === family : nk(r.name) === family || nk(r.name) === nk(blName)));
  }
  const pickRow = (rows, x) => rows.filter(r => (r.line === null || r.line === x.l.no) && (!r.color || colorEq(r.color, x.c.color)))
    .sort((a, b) => (b.line !== null) * 4 + !!b.gmt * 2 + !!b.color - ((a.line !== null) * 4 + !!a.gmt * 2 + !!a.color))[0];
  function techPer(l, unit) {
    const kind = lineKind(l), m = measureOf(l);
    if (kind === 'input') return null;
    if (kind === 'chart' || kind === 'sized') return unit === 'Pcs' && m ? { per: m.count, basis: 'Tech pack count' } : null;
    if (kind === 'cut') {
      if (unit === 'Pcs') return { per: m.count, basis: 'Tech pack count' };
      const v = m.len === null ? null : convert(m.count * m.len, 'Inch', unit);
      return v === null ? null : { per: v, basis: 'Tech pack cut length', soft: true };
    }
    if (unit !== 'Pcs' && unit !== 'Set') return null;
    const q = /^[\d.]+$/.test(l.commonQty) ? +l.commonQty : locationCount(l) || null;
    return q ? { per: q, basis: 'Tech pack quantity' } : null;
  }

  /* ---------- the check ---------- */
  const DEFAULTS = { maxPcs: 6, maxLen: 6, maxPack: 8, absPcs: 5, absLen: 5, absCone: 2 };
  const RANK = { 'DEFECT': 0, 'CHECK': 1, 'NOT VERIFIED': 2, 'OK': 3 };

  // lengths typed in the consumption file for one BOM line, by size key
  let LEN = new Map();
  function typedLengths(st, l, zs) {
    const ov = { lengths: {} };
    for (const r of zs.rows) {
      const nsz = nk(r.key.replace(/^Waist /, 'W')), v = LEN.get(`${nk(st.code)}|${l.no}|${nsz}`) ?? LEN.get(`${nk(st.code)}||${nsz}`);
      if (v !== undefined) ov.lengths[r.key] = v;
    }
    return ov;
  }
  function check(styles, pos, bookings, cons, opt) {
    opt = { ...DEFAULTS, ...(opt || {}) };
    cons = cons || { rows: [], warnings: [] }; cons.rows.forEach(r => r.used = false); LEN = cons.lengths || new Map();
    const M = matchOrders(styles, pos), matched = M.matched, poNos = pos.map(p => nk(p.po));
    const out = bookings.map(bk => ({ bk, rows: [], notes: bk.warnings.map(t => ({ sev: 'DEFECT', text: t })) }));
    const groups = new Map(), covered = new Map();

    const rowOf = (o, bl, extra) => Object.assign({
      'Status': 'OK', 'Booking': o.bk.ref, 'SL': bl.sl || '', 'Excel row': bl.row || '', 'Style': bl.style || '', 'Garment color': bl.gmt || '', 'Item code': bl.code || '', 'Item name': bl.name || '',
      'Item color': bl.color || '', 'Item size': bl.size || '', 'Booked': bl.qty ?? '', 'Required': '', 'Unit': bl.unit || '', 'Difference': '', 'Difference %': '',
      'Booked GMT qty': bl.gmtQty ?? '', 'PO GMT qty': '', 'Consumption / GMT': '', 'Checked against': '', _f: []
    }, extra);
    const flag = (row, sev, text) => { if (!row._f.some(f => f.text === text)) row._f.push({ sev, text }); };

    /* 1. put every booking line into a requirement group */
    for (const o of out) {
      const bk = o.bk;
      if (!bk.supplier) o.notes.push({ sev: 'CHECK', text: 'Supplier ("TO:") is blank.' });
      const ship = pos.map(p => Date.parse(p.shipDate)).filter(Boolean);
      if (bk.delivery && ship.length && Date.parse(bk.delivery) > Math.min(...ship)) o.notes.push({ sev: 'CHECK', text: `Delivery date ${bk.delivery} is after the PO ship date.` });
      if (out.some(x => x !== o && x.bk.ref === bk.ref)) o.notes.push({ sev: 'CHECK', text: `PO REF ${bk.ref} was uploaded more than once.` });
      for (const bl of bk.lines) {
        const fail = (sev, text) => { const r = rowOf(o, bl); flag(r, sev, text); o.rows.push(r); };
        const cw = findColorway(bl, styles, matched);
        const poNo = nk(bl.po);
        const poWrong = /^\d+$/.test(poNo) && !poNos.includes(poNo) ? `PO No ${bl.po} is not among the uploaded PO(s)` : '';
        if (cw.error) { fail(cw.st ? 'DEFECT' : 'NOT VERIFIED', cw.error); continue; }
        const pk = packKind(bl);
        let C = pk ? { family: nk(bl.name), list: [] } : candidates(bl, cw);
        const own = fileRows(cons, cw, C.family, bl.name);
        if (C.error && bl.unit === 'Cone' && own.length) C.notInPack = C.error;
        if (C.error && !C.notInPack) {
          fail('DEFECT', C.error);
          if (bl.gmt && cw.gmtWrong) flag(o.rows[o.rows.length - 1], 'DEFECT', `Garment color "${bl.gmt}" does not match ${cw.token} (${cw.title})`);
          continue;
        }
        const key = `${cw.token}|${C.family}`;
        if (!groups.has(key)) groups.set(key, { cw, family: C.family, pk, parts: [] });
        groups.get(key).parts.push({ o, bl, C, own, poWrong, gmtWrong: cw.gmtWrong });
      }
    }

    /* 2. inside each colorway + item, join lines that share BOM lines, then compare quantities */
    for (const g of groups.values()) {
      const { cw } = g, mine = matched.filter(p => p.token === cw.token && p.style === cw.st), gmtAll = sum(mine, p => p.qty);
      const own = g.parts[0].own, totalOnly = own.some(r => r.line === null && !r.color);
      const sets = [];
      for (const part of g.parts) {
        const nos = g.pk ? [g.pk] : totalOnly ? ['all'] : part.C.list.length ? part.C.list.map(x => x.l.no) : ['file'];
        const hit = sets.filter(s => nos.some(n => s.nos.has(n)));
        const s = hit.shift() || (sets.push({ nos: new Set(), parts: [], lines: new Map() }), sets[sets.length - 1]);
        for (const h of hit) { h.nos.forEach(n => s.nos.add(n)); s.parts.push(...h.parts); h.lines.forEach((v, k) => s.lines.set(k, v)); sets.splice(sets.indexOf(h), 1); }
        nos.forEach(n => s.nos.add(n)); s.parts.push(part);
        const lines = totalOnly ? cw.st.bom.map(l => ({ l, c: colorFor(cw.st, l, { token: cw.token }) })).filter(x => x.c && part.C.list.some(y => y.l.code === x.l.code)) : part.C.list;
        lines.forEach(x => s.lines.set(x.l.no, x));
      }
      for (const s of sets) {
        const lines = [...s.lines.values()], parts = s.parts, first = parts[0], unit = first.bl.unit;
        const cone = unit === 'Cone' ? +((first.bl.desc || first.bl.name).match(/(\d{3,5})\s*M(?!M)\b/i) || [])[1] || 0 : 0;
        lines.forEach(x => covered.set(`${cw.token}|${cw.st.code}|${x.l.no}`, true));
        if (g.pk) covered.set(`${cw.token}|pack|${g.pk}`, true);

        // consumption for the whole set
        let per = 0, waste = null, basis = [], soft = false, why = '';
        const fileUse = (r) => {
          let v = r.per, u = unit;
          if (unit === 'Cone') {
            if (r.unit === 'Cone') u = 'Cone'; else if (PER_M[r.unit]) { if (!cone) { why = 'Cone length not found in the thread description'; return null; } v = convert(r.per, r.unit, 'Mtr') / cone; }
            else { why = `Consumption unit ${r.unit} cannot be changed to cones`; return null; }
          } else { v = convert(r.per, r.unit, u); if (v === null) { why = `Consumption file unit ${r.unit} cannot be changed to ${unit}`; return null; } }
          r.used = true; return { per: v, waste: r.waste, basis: 'Consumption file', text: `${r.per} ${r.unit}` };
        };
        const items = [], cross = [];
        if (g.pk) {
          const r = own[0];
          if (r) items.push(fileUse(r));
          else if (g.pk !== 'sticker' && mine.every(p => p.ppc > 0)) items.push({ fixed: Math.ceil(sum(mine, p => p.qty / p.ppc) - 1e-9), basis: 'PO pieces per carton', soft: true, pack: true });
          else why = g.pk === 'sticker' ? 'No rule for carton stickers in the tech pack or PO - add it to the consumption file' : 'PO has no pieces-per-carton';
        } else if (totalOnly) items.push(fileUse(own.find(r => r.line === null && !r.color)));
        else if (!lines.length) items.push(fileUse(own[0]));
        else for (const x of lines) {
          const r = pickRow(own, x);
          const v = r ? fileUse(r) : techPer(x.l, unit);
          // pieces: with an ERP consumption file the tech pack count is still checked - both must agree
          if (r && v && unit === 'Pcs') {
            const t = techPer(x.l, unit);
            if (t && Math.abs(t.per - v.per) > 1e-6) cross.push(`Consumption file says ${r.per} per garment but the tech pack count is ${t.per} (BOM line ${x.l.no})`);
            else if (t) v.basis = 'Consumption file + tech pack';
          }
          if (!v) { why = why || (unit === 'Cone' ? 'Thread consumption needed in the consumption file' : `Consumption in ${unit || '?'} needed in the consumption file`); items.push(null); }
          else {
            // one file row for a colour (no BOM line) covers all lines of that colour: count it once
            if (r && r.line === null && items.some(i => i && i.row === r)) continue;
            items.push({ ...v, row: r, x });
          }
        }
        const known = items.length && items.every(Boolean);
        if (known) {
          basis = uniq(items.map(i => i.basis)); soft = items.some(i => i.soft);
        }
        const wasteOf = i => 1 + (i.waste || 0) / 100;
        const required = list => known ? sum(items, i => i.fixed !== undefined ? i.fixed : sum(list, p => p.qty) * i.per * wasteOf(i)) : null;
        const isZip = lines.length && lines.every(x => ['chart', 'sized'].includes(lineKind(x.l)));

        const isNeck = !isZip && known && lines.length && lines.every(x => bySize(x.l));
        // split by zipper length where the lengths can be worked out
        let buckets = null;
        if (isZip && known) {
          const map = new Map(); let unknown = 0;
          for (const i of items) {
            const x = i.x || lines[0], zs = zipSizes(cw.st, x.l, mine), ov = typedLengths(cw.st, x.l, zs);
            for (const p of mine) {
              const lf = lengthFor(zs, p, ov), len = lf && lf.value;
              if (!len) { unknown += p.qty; continue; }
              const k = Math.round(len * 1000) / 1000, b = map.get(k) || { len: k, req: 0, gmt: new Map(), sizes: new Set(), parts: [] };
              b.req += p.qty * i.per * wasteOf(i); b.gmt.set(p.row, p.qty); b.sizes.add(p.sz.label); map.set(k, b);
            }
          }
          if (!unknown) buckets = map;
        }

        const emit = (plist, req, gmt, label, extraFlags) => {
          const booked = r2(sum(plist, p => p.bl.qty));
          const o = plist.length ? plist[0].o : first.o, bl = plist.length ? plist[0].bl : { ...first.bl, row: '', size: label, qty: 0, gmtQty: null };
          const row = rowOf(o, bl, {
            'Excel row': plist.map(p => p.bl.row).join(', '), 'SL': uniq(plist.map(p => p.bl.sl).filter(Boolean)).join(', ') || bl.sl,
            'Item size': uniq(plist.map(p => p.bl.size).filter(Boolean)).join(' | ') || label || '', 'Booked': booked,
            'Booked GMT qty': plist.some(p => p.bl.gmtQty !== null && p.bl.gmtQty !== undefined) ? sum(plist, p => p.bl.gmtQty || 0) : '',
            'PO GMT qty': gmt, 'Checked against': basis.join(' + ') + (lines.length ? ` (BOM line ${lines.map(x => x.l.no).join(', ')})` : '')
          });
          row['Item name'] = uniq(plist.map(p => p.bl.name).filter(Boolean)).join(' | ') || bl.name;
          for (const t of cross) flag(row, 'CHECK', t);
          const others = uniq(plist.map(p => p.o)).filter(x => x !== o);
          for (const o2 of others) flag(row, 'CHECK', `The same item is also booked in ${o2.bk.ref} - quantities are added together`);
          if (uniq(plist.map(p => p.bl.unit)).length > 1) flag(row, 'NOT VERIFIED', `Booked in different units: ${uniq(plist.map(p => p.bl.unit)).join(', ')}`);
          if (req === null) { flag(row, 'NOT VERIFIED', why || 'Quantity could not be calculated'); }
          else {
            row['Required'] = r2(req); row['Difference'] = r2(booked - req); row['Difference %'] = req ? r2((booked - req) / req * 100) : '';
            const pers = items.map(i => i.fixed !== undefined ? `${i.fixed} cartons` : i.text || String(Math.round(i.per * 10000) / 10000));
            row['Consumption / GMT'] = pers.join(' + ') + (items.some(i => i.waste) ? ` (+${uniq(items.map(i => i.waste || 0)).join('/')}% wastage)` : '');
            const len = unit === 'Yd' || unit === 'Mtr', pack = items.some(i => i.pack);
            const pct = pack ? opt.maxPack : len || unit === 'Cone' ? opt.maxLen : opt.maxPcs, abs = unit === 'Cone' ? opt.absCone : len ? opt.absLen : opt.absPcs;
            const min = unit === 'Cone' ? Math.ceil(req - 1e-6) : len ? Math.floor(req + 1e-6) : Math.ceil(req - 1e-6);
            const max = Math.max(req * (1 + pct / 100), Math.ceil(req - 1e-6) + abs);
            if (!plist.length) flag(row, 'DEFECT', `Not booked: ${r2(req)} ${unit} needed`);
            else if (booked < min - 1e-6) {
              const stock = plist.map(p => p.bl.rem).find(t => /stock/i.test(t));
              flag(row, pack || stock ? 'CHECK' : 'DEFECT', `Short by ${r2(req - booked)} ${unit}` + (stock ? ` - booking remark: "${stock}"` : ''));
            } else if (booked > max + 1e-6) flag(row, soft ? 'CHECK' : 'DEFECT', `Excess ${r2(booked - req)} ${unit} (+${r2((booked - req) / req * 100)}%, limit ${pct}%)`);
          }
          if (row['Booked GMT qty'] !== '' && gmt !== '' && row['Booked GMT qty'] !== gmt) flag(row, 'DEFECT', `GMT qty ${row['Booked GMT qty']} in booking, PO says ${gmt}`);
          for (const p of plist) {
            if (p.poWrong) flag(row, 'DEFECT', p.poWrong);
            if (p.gmtWrong) flag(row, 'DEFECT', `Garment color "${p.bl.gmt}" does not match ${cw.token} (${cw.title})`);
            if (p.C.colorWrong) {
              const asGarment = normColor(cw.title) === normColor(p.bl.color);
              flag(row, asGarment ? 'CHECK' : 'DEFECT', p.C.colorWrong + (asGarment ? ' (the booking shows the garment color name)' : ''));
            }
            if (p.C.notInPack) flag(row, 'CHECK', `${p.C.notInPack} - quantity is checked against the consumption file only`);
            itemChecks(row, p.bl, lines, cw, flag);
          }
          (extraFlags || []).forEach(f => flag(row, f[0], f[1]));
          o.rows.push(row);
          // every file that shares this quantity shows it too, so no file can look clean while the combined quantity is wrong
          for (const o2 of others) {
            const theirs = plist.filter(p => p.o === o2);
            o2.rows.push({ ...row, 'Booking': o2.bk.ref, 'SL': uniq(theirs.map(p => p.bl.sl).filter(Boolean)).join(', '), 'Excel row': theirs.map(p => p.bl.row).join(', '), 'Booked': r2(sum(theirs, p => p.bl.qty)),
              _f: [{ sev: 'CHECK', text: `The same item is also booked in ${o.bk.ref} - together ${booked}` }, ...row._f.filter(f => !/also booked in/.test(f.text))] });
          }
          return row;
        };

        if (buckets) {
          const left = new Set(parts);
          for (const b of [...buckets.values()].sort((a, b) => a.len - b.len)) {
            const plist = parts.filter(p => { const d = toInches(p.bl.size); return d !== null && Math.abs(d - b.len) < 0.01; });
            plist.forEach(p => left.delete(p));
            const row = emit(plist, b.req, sum([...b.gmt.values()], q => q), `${b.len} INCH`);
            row['Item size'] = `${b.len} INCH`;
            if (!plist.length) flag(row, 'DEFECT', `Length ${b.len}" is needed for garment size ${[...b.sizes].join(', ')}`);
          }
          for (const p of left) {
            const row = emit([p], 0, 0, '', [['DEFECT', `Length "${p.bl.size}" is not needed by any garment size on the PO (needed: ${[...buckets.keys()].sort((a, b) => a - b).join(', ')})`]]);
            row._f = row._f.filter(f => !/^Excess|^GMT qty/.test(f.text)); row['Difference %'] = '';
          }
        } else if (isNeck) {
          // neck labels are booked size wise: one booking row per garment size
          const bySz = new Map();
          for (const p of mine) { const k = p.sz.label; if (!bySz.has(k)) bySz.set(k, { sz: p.sz, list: [] }); bySz.get(k).list.push(p); }
          const keys = b => [nk(b.sz.label), nk(b.sz.label.replace(/ Regular$/, '')), nk(b.sz.size + (b.sz.group || ''))];
          const left = new Set(parts), plain = [...bySz.values()];
          const take = new Map([...bySz.keys()].map(k => [k, []]));
          for (const p of parts) {
            const t = nk(p.bl.size), hit = plain.find(b => keys(b).includes(t)) || (plain.filter(b => nk(b.sz.size) === t).length === 1 ? plain.find(b => nk(b.sz.size) === t) : null);
            if (hit) { take.get(hit.sz.label).push(p); left.delete(p); }
          }
          for (const b of [...bySz.values()].sort((a, c) => a.sz.sort - c.sz.sort)) {
            const plist = take.get(b.sz.label), row = emit(plist, required(b.list), sum(b.list, p => p.qty), b.sz.label);
            row['Item size'] = row['Item size'] || b.sz.label;
            if (!plist.length) flag(row, 'DEFECT', `Neck label for garment size ${b.sz.label} is not booked (${sum(b.list, p => p.qty)} pcs)`);
          }
          for (const p of left) {
            const row = emit([p], 0, 0, '', [['CHECK', `Neck label size "${p.bl.size}" does not match any garment size on the PO (sizes: ${[...bySz.keys()].join(', ')}) - neck labels must be booked size wise`]]);
            row._f = row._f.filter(f => !/^Excess|^GMT qty/.test(f.text)); row['Difference %'] = '';
          }
        } else if (isZip) {
          const extra = known ? [['CHECK', 'Zipper length is not in the tech pack measurement chart - only the total quantity is checked']] : [];
          emit(parts, required(mine), gmtAll, '', extra);
        } else {
          const dup = parts.filter(p => parts.some(q => q !== p && q.bl.name === p.bl.name && q.bl.size === p.bl.size && q.bl.desc === p.bl.desc && q.bl.ccode === p.bl.ccode && q.bl.color === p.bl.color));
          emit(parts, required(mine), gmtAll, '', dup.length ? [['CHECK', `The same line appears ${dup.length} times (rows ${dup.map(p => p.bl.row).join(', ')})`]] : []);
        }
      }
    }

    /* 3. an item booked for one colorway must be booked for every colorway that needs it */
    const families = new Map();
    for (const g of groups.values()) if (!families.has(g.family)) families.set(g.family, g);
    const inFamily = (l, f) => familyOf(l) === f;
    for (const g of families.values()) {
      const sample = g.parts[0], unit = sample.bl.unit, missing = [];
      for (const token of uniq(matched.map(p => p.token))) {
        const mine = matched.filter(p => p.token === token), st = mine[0].style, gmt = sum(mine, p => p.qty);
        const cwTitle = (st.bom.flatMap(l => l.colors).find(c => nk(st.cwCode(c.title)) === token) || {}).title || '';
        const lines = g.pk ? [] : st.bom.filter(l => inFamily(l, g.family));
        const need = g.pk ? (covered.has(`${token}|pack|${g.pk}`) ? [] : [[]]) :
          [...lines.map(l => ({ l, c: colorFor(st, l, { token }) })).filter(x => x.c && !covered.has(`${token}|${st.code}|${x.l.no}`))
            .reduce((m, x) => { const k = unit === 'Cone' ? normColor(x.c.color) : x.l.no; return m.set(k, [...(m.get(k) || []), x]); }, new Map()).values()];
        if (lines.length && !lines.some(l => colorFor(st, l, { token })))
          sample.o.notes.push({ sev: 'CHECK', text: `${token}: item ${lines[0].code} ${itemName(lines[0]).slice(0, 45)} is in the tech pack but has no color for this colorway, and it is not booked. Please confirm.` });
        for (const xs of need) {
          const x = xs[0], bl = { style: token, gmt: cwTitle, code: x ? (/^BAZ/.test(g.family) ? 'BAZ-' + g.family.slice(3) : x.l.code) : '', name: sample.bl.name, color: x ? x.c.color : '', unit };
          const row = rowOf(sample.o, bl, { 'Booked': 0, 'PO GMT qty': gmt, 'Checked against': x ? `BOM line ${xs.map(y => y.l.no).join(', ')}: ${uniq(xs.map(y => y.l.locations)).join(' | ')}` : 'PO' });
          let req = null;
          if (x) {
            row['Item name'] = itemName(x.l);
            const per = xs.map(y => { const r = pickRow(fileRows(cons, { st, token, title: cwTitle }, g.family, sample.bl.name), y); if (r && PER_M[r.unit] !== undefined === (PER_M[unit] !== undefined)) { const v = convert(r.per, r.unit, unit); if (v !== null) { r.used = true; return v * (1 + r.waste / 100); } } const t = techPer(y.l, unit); return t ? t.per : null; });
            if (per.every(v => v !== null)) req = sum(per, v => v) * gmt;
          } else if (g.pk === 'carton' || g.pk === 'blister') { if (mine.every(p => p.ppc > 0)) req = Math.ceil(sum(mine, p => p.qty / p.ppc) - 1e-9); }
          if (req !== null) { row['Required'] = r2(req); row['Difference'] = r2(-req); row['Difference %'] = -100; }
          flag(row, 'DEFECT', `Not booked for ${token}${x ? ` (${x.c.color || 'color not given'}, ${x.l.locations})` : ''}, although this item is booked for other styles`);
          sample.o.rows.push(row); missing.push({ row, req });
        }
      }
      // one over-booked line that matches the total of the missing styles: probably everything was put on one style
      if (missing.length && missing.every(m => m.req !== null)) {
        for (const r of out.flatMap(o => o.rows)) {
          if (!r._f.some(f => /^Excess/.test(f.text)) || !(r['Item code'] && nk(r['Item code']) === g.family)) continue;
          const all = r.Required + sum(missing, m => m.req);
          if (Math.abs(r.Booked - all) / all <= 0.1) flag(r, 'DEFECT', `This quantity looks like the total of ${missing.length + 1} styles (${r2(all)} needed together) booked on one style`);
        }
      }
    }

    /* 4. tech pack items that appear in none of the uploaded bookings (information only) */
    const bookedFam = new Set([...groups.values()].map(g => g.family)), uncovered = [];
    for (const token of uniq(matched.map(p => p.token))) {
      const mine = matched.filter(p => p.token === token), st = mine[0].style;
      for (const l of st.bom) {
        const c = colorFor(st, l, { token }); if (!c) continue;
        if (!bookedFam.has(familyOf(l))) uncovered.push({ 'Style': token, 'BOM line': l.no, 'Item code': l.code, 'Item name': itemName(l), 'Item color': c.color, 'Location': l.locations, 'PO GMT qty': sum(mine, p => p.qty) });
      }
    }

    /* 5. file level notes and verdict */
    for (const o of out) {
      if (o.bk.isThread && styles.some(s => s.bom.some(l => /astra/i.test(l.product)))) {
        const other = uniq(o.bk.lines.map(l => l.name).filter(n => !/astra/i.test(n)).map(n => n.replace(/\s*TEX\s*\d+.*$/i, '')));
        if (other.length) o.notes.push({ sev: 'CHECK', text: `Tech packs name Astra thread; this booking also uses ${other.join(', ')}. Confirm the thread quality is approved.` });
      }
      const codes = new Map();
      for (const l of o.bk.lines) if (zipNo(l.code) && l.ccode) { const k = normColor(l.color); if (!codes.has(k)) codes.set(k, new Set()); codes.get(k).add(l.ccode); }
      for (const [k, s] of codes) if (s.size > 1) o.notes.push({ sev: 'CHECK', text: `Zipper color ${k} has different color codes: ${[...s].join(', ')}.` });
      for (const r of o.rows) {
        r._f.sort((a, b) => RANK[a.sev] - RANK[b.sev]);
        r.Status = r._f.length ? r._f[0].sev : 'OK';
        r['Findings'] = r._f.map(f => f.text).join('; ');
      }
      o.rows.sort((a, b) => (parseInt(a.SL) || 999) - (parseInt(b.SL) || 999) || String(a.Style).localeCompare(String(b.Style)) || (toInches(a['Item size']) || 0) - (toInches(b['Item size']) || 0));
      const count = s => o.rows.filter(r => r.Status === s).length + o.notes.filter(n => n.sev === s).length;
      o.counts = { defect: count('DEFECT'), check: count('CHECK'), unverified: count('NOT VERIFIED'), ok: o.rows.filter(r => r.Status === 'OK').length };
      o.verdict = o.counts.defect ? 'NOT READY' : o.counts.check || o.counts.unverified ? 'CONFIRM FIRST' : 'READY';
    }
    // the same style / color / item in two consumption files with different values
    const seen = new Map(), clash = [];
    for (const r of cons.rows) { if (!r.erp) continue; const k = [r.style, r.gmt, r.code, nk(r.color)].join('|'), o = seen.get(k); if (!o) seen.set(k, r); else if (Math.abs(o.per - r.per) > 1e-6) clash.push(`${r.where} and ${o.where}: style ${r.style} item ${r.code} has two different consumptions (${r.per} / ${o.per}) - the first one is used.`); }
    const notes = [...M.warns, ...cons.warnings, ...clash, ...cons.rows.filter(r => !r.used).map(r => `${r.where}: not used (no booked item matches this style / item).`)];
    return { files: out, uncovered, notes, matched, options: opt };
  }

  /* checks on a single booking line that do not depend on quantity */
  function itemChecks(row, bl, lines, cw, flag) {
    if (!lines.length) return;
    if (/^\d+\.\d+(\.\d+)?$/.test(bl.ccode)) {
      const ok = lines.some(x => !x.l.legacy || bl.ccode === x.l.legacy || bl.ccode === `${x.l.legacy}.${x.c.id}`);
      if (!ok) flag(row, 'DEFECT', `Item C. Code ${bl.ccode} - tech pack says ${uniq(lines.map(x => `${x.l.legacy} (color ID ${x.c.id})`)).join(' / ')}`);
    }
    if (bl.unit === 'Cone') {
      const refs = uniq(lines.flatMap(x => x.c.color.match(/\bC\d{4}\b/g) || []));
      if (lines.every(x => /\bC\d{4}\b/.test(x.c.color)) && bl.ccode && !refs.includes(nk(bl.ccode))) flag(row, 'CHECK', `Shade ${bl.ccode} - tech pack shows ${refs.join(', ')}`);
      return;
    }
    const cut = lines.map(x => lineKind(x.l) === 'cut' && measureOf(x.l)).filter(m => m && m.len);
    const d = dimension(bl.desc);
    if (cut.length && d !== null && /CORD|DRAWSTRING/i.test(bl.name) && d > 5 && !cut.some(m => Math.abs(m.len - d) < 0.01)) flag(row, 'CHECK', `Length ${d}" in the booking description - tech pack cut length is ${uniq(cut.map(m => m.len + '"')).join(' / ')}`);
    if (/POLY/i.test(bl.name) && !/BLISTER/i.test(bl.name)) {
      const a = str(bl.size).match(/W\s*-?\s*(\d+)\D+?L\s*-?\s*(\d+)/i), b = lines.map(x => itemName(x.l).match(/(\d+)\s*"\s*x\s*(\d+)\s*"/i)).find(Boolean);
      if (a && b && (a[1] !== b[1] || a[2] !== b[2])) flag(row, 'CHECK', `Poly bag size ${a[1]}" x ${a[2]}" - tech pack says ${b[1]}" x ${b[2]}"`);
    }
    if (zipNo(bl.code)) {
      const fixed = lines.filter(x => lineKind(x.l) === 'sized').map(x => measureOf(x.l).len), d2 = toInches(bl.size);
      const typed = lines.flatMap(x => [...LEN].filter(([k]) => k.startsWith(`${nk(cw.st.code)}|${x.l.no}|`) || k.startsWith(`${nk(cw.st.code)}||`)).map(([, v]) => v));
      if (typed.some(v => Math.abs(v - d2) < 0.01)) return;
      if (fixed.length === lines.length && d2 !== null && !fixed.some(v => Math.abs(v - d2) < 0.01)) flag(row, 'DEFECT', `Zipper length ${d2}" - tech pack says ${uniq(fixed).join(' / ')}"`);
    }
  }

  /* ---------- Excel files ---------- */
  const COLS = ['Status', 'Booking', 'SL', 'Style', 'Garment color', 'Item code', 'Item name', 'Item color', 'Item size', 'Booked', 'Required', 'Unit', 'Difference', 'Difference %', 'Booked GMT qty', 'PO GMT qty', 'Consumption / GMT', 'Findings', 'Checked against', 'Excel row'];
  const FILL = { 'DEFECT': 6, 'CHECK': 3, 'NOT VERIFIED': 4, 'OK': 7, 'NOT READY': 6, 'CONFIRM FIRST': 3, 'READY': 7 };
  function reportSheets(res, rows, date) {
    const head = c => c.map(v => ({ v, s: 1 }));
    const W = { 'Status': 13, 'Booking': 30, 'SL': 5, 'Item name': 34, 'Findings': 70, 'Checked against': 34, 'Consumption / GMT': 18, 'Item size': 20, 'Garment color': 14, 'Item color': 14 };
    const table = (name, list) => ({ name, rows: [head(COLS), ...list.map(r => COLS.map(c => ({ v: r[c], s: c === 'Status' ? FILL[r.Status] : 2 })))], widths: COLS.map(c => W[c] || 10), freeze: 1, filter: 1 });
    const vh = ['Booking', 'Supplier', 'Book No', 'Verdict', 'Defects', 'To confirm', 'Not verified', 'OK', 'File'];
    const verdict = [[{ v: 'BOOKING CHECK REPORT - Berne', s: 5 }], [{ v: `Checked: ${date}   |   Allowed extra: pieces ${res.options.maxPcs}%, metre / yard / cone ${res.options.maxLen}%, cartons ${res.options.maxPack}%`, s: 0 }], [], head(vh),
      ...res.files.map(o => [o.bk.ref, o.bk.supplier, o.bk.bookNo, o.verdict, o.counts.defect, o.counts.check, o.counts.unverified, o.counts.ok, o.bk.file].map((v, i) => ({ v, s: i === 3 ? FILL[o.verdict] : 2 }))),
      [], head(['Booking', 'Level', 'Note']), ...res.files.flatMap(o => o.notes.map(n => [{ v: o.bk.ref }, { v: n.sev, s: FILL[n.sev] }, { v: n.text }]))];
    const uc = ['Style', 'BOM line', 'Item code', 'Item name', 'Item color', 'Location', 'PO GMT qty'];
    return [
      { name: 'Verdict', rows: verdict, widths: [34, 38, 16, 52, 10, 12, 13, 8, 48], freeze: 0 },
      table('Problems', rows.filter(r => r.Status !== 'OK')),
      table('Full check', rows),
      { name: 'Not in these bookings', rows: [head(uc), ...res.uncovered.map(r => uc.map(c => ({ v: r[c] })))], widths: [11, 9, 10, 60, 18, 40, 11], freeze: 1, filter: 1 },
      { name: 'Notes', rows: [head(['Tech pack / PO / consumption notes']), ...(res.notes.length ? res.notes : ['None']).map(v => [{ v }])], widths: [130], freeze: 0 }
    ];
  }

  /* consumption file template: tech pack lines used by the PO; the ones the check still needs come first */
  function templateSheets(styles, pos, res) {
    const matched = matchOrders(styles, pos).matched;
    const cols = ['Needed now', 'Style', 'BOM line', 'Item code', 'Item name', 'Location', 'Tech pack colors', 'Tech pack value', 'Consumption', 'Unit', 'Wastage %'];
    const open = res ? res.files.flatMap(o => o.rows).filter(r => /consumption/i.test(r.Findings)) : [];
    const rows = [];
    for (const st of uniq(matched.map(p => p.style))) for (const l of st.bom) {
      const tokens = uniq(matched.filter(p => p.style === st).map(p => p.token)).filter(t => colorFor(st, l, { token: t }));
      if (!tokens.length) continue;
      const kind = lineKind(l), need = open.some(r => tokens.some(t => r.Style.includes(t) || r.Style === st.code) && new RegExp(`BOM line [\\d, ]*\\b${l.no}\\b`).test(r['Checked against']) && r.Style.includes(st.code));
      const m = measureOf(l);
      rows.push({ 'Needed now': need ? 'YES' : '', 'Style': st.code, 'BOM line': l.no, 'Item code': l.code, 'Item name': itemName(l), 'Location': l.locations,
        'Tech pack colors': uniq(tokens.map(t => `${t}: ${colorFor(st, l, { token: t }).color}`)).join('; '), 'Tech pack value': l.measure !== 'NA' ? l.measure : l.commonQty, 'Consumption': '',
        'Unit': isThread(l) ? 'Mtr' : kind === 'input' || (m && kind === 'cut') ? 'Yd' : 'Pcs', 'Wastage %': '' });
    }
    for (const r of open.filter(r => /carton stickers/i.test(r.Findings))) rows.push({ 'Needed now': 'YES', 'Style': r.Style.split(' ').pop(), 'BOM line': '', 'Item code': '', 'Item name': r['Item name'], 'Location': '', 'Tech pack colors': '', 'Tech pack value': '', 'Consumption': '', 'Unit': 'Pcs', 'Wastage %': '' });
    rows.sort((a, b) => (b['Needed now'] === 'YES') - (a['Needed now'] === 'YES'));
    const W = [11, 10, 9, 10, 55, 36, 36, 16, 13, 7, 11];
    const zc = ['Style', 'BOM line', 'Item code', 'Location', 'Size', 'Garment qty', 'Tech pack length', 'Actual length'], zr = [];
    for (const st of uniq(matched.map(p => p.style))) for (const l of st.bom) {
      if (!['chart', 'sized'].includes(lineKind(l))) continue;
      const mine = matched.filter(p => p.style === st && colorFor(st, l, p));
      if (!mine.length) continue;
      for (const r of zipSizes(st, l, mine).rows) zr.push([st.code, l.no, l.code, l.locations, r.label, r.qty, r.tech ? r.tech.text : 'NOT FOUND', ''].map((v, i) => ({ v, s: i === 7 ? 3 : 2 })));
    }
    return [{ name: 'Consumption', rows: [cols.map(v => ({ v, s: 1 })), ...rows.map(r => cols.map(c => ({ v: r[c], s: c === 'Consumption' || c === 'Wastage %' ? 3 : 2 })))], widths: W, freeze: 1, filter: 1 },
      { name: 'Zipper lengths', rows: [zc.map(v => ({ v, s: 1 })), ...zr], widths: [11, 9, 10, 40, 14, 12, 16, 14], freeze: 1, filter: 1 }];
  }

  const api = { readXlsx, parseBooking, parseConsumption, check, reportSheets, templateSheets, DEFAULTS, COLS };
  if (typeof module !== 'undefined') module.exports = api; else root.BerneCheck = api;
})(typeof self !== 'undefined' ? self : this);
