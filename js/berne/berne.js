/* Berne booking core: tech pack (PDF) and PO (Excel) reading by header words, booking creation, Excel export. Works in browser and Node. */
(function (root) {
/* ---------- Berne spec parser: works on positioned text items {x,y,w,s} per page ---------- */
const SpecParser = (() => {
  const clean = s => s.replace(/[-]/g, '✓').replace(/\s+/g, ' ').trim();

  // join text fragments of one cell into a string (handles ligature splits such as "Speci"+"fi"+"cation")
  function cellText(items) {
    if (!items.length) return '';
    const sorted = [...items].sort((a, b) => a.y - b.y || a.x - b.x);
    const lines = [];
    for (const it of sorted) {
      const l = lines.find(l => Math.abs(l.y - it.y) <= 3);
      if (l) l.items.push(it); else lines.push({ y: it.y, items: [it] });
    }
    return clean(lines.map(l => {
      l.items.sort((a, b) => a.x - b.x);
      let out = '', end = null;
      for (const it of l.items) {
        out += (end !== null && it.x - end > 1.2 ? ' ' : '') + it.s;
        end = it.x + it.w;
      }
      return out;
    }).join(' '));
  }
  const find = (items, re) => items.filter(i => re.test(i.s.trim()));
  const footer = items => items.find(i => /^Displaying\b/.test(i.s));
  const totalOf = items => { const f = footer(items); const m = f && f.s.match(/of (\d+) results/); return m ? +m[1] : null; };

  /* ----- style properties and colorways ----- */
  function parseProps(pages, style) {
    for (const p of pages) {
      const label = re => p.items.find(i => re.test(i.s.trim()));
      const code = label(/^Style Code$/);
      if (code) {
        const valueFor = (re, multi) => {
          const l = label(re); if (!l) return '';
          const stop = p.items.filter(i => i.x >= l.x - 3 && i.x <= l.x + 3 && i.y > l.y + 5).sort((a, b) => a.y - b.y)[0];
          const y1 = stop ? stop.y - 5 : l.y + (multi ? 60 : 10);
          const nextCol = p.items.filter(i => i.x > l.x + 150 && Math.abs(i.y - l.y) < 8).map(i => i.x);
          const right = l.x < 300 ? 415 : 800;
          return cellText(p.items.filter(i => i.x > l.x + 80 && i.x < right && i.y > l.y - 5 && i.y < y1));
        };
        style.code = valueFor(/^Style Code$/) || style.code;
        style.name = valueFor(/^Style Detail Name$/, true) || style.name;
        style.season = valueFor(/^Initial Year\/Season$/);
        style.sizeRange = valueFor(/^Size Range$/, true);
        style.sizesText = valueFor(/^Sizes$/, true);
        break;
      }
    }
  }

  /* ----- BOM ----- */
  // columns are recognised by the WHOLE wording of each heading (all its lines joined), never by position or by a single word
  const HEADINGS = [['image', /^image$/], ['main', /^mainmaterial$/], ['product', /^product$/], ['code', /^materialcode$/], ['legacy', /^legacy(part)?#?$/],
    ['matdesc', /^materialdescription$/], ['mtype', /^(material)?type$/], ['subtype', /^(material)?subtype$/], ['placement', /^placement$/], ['locations', /^locations?$/],
    ['comments', /^trackingcomments?$/], ['uom', /^uom$/], ['commonQty', /^commonqty$/], ['measure', /^(qty)?measurement$/], ['devType', /^componentdevelopmenttype$/], ['supplier', /^supplier$/]];
  const range = items => { const f = footer(items), m = f && f.s.match(/(\d+)\s*-\s*(\d+) of (\d+)/); return m ? { from: +m[1], to: +m[2], of: +m[3] } : null; };

  function bomColumns(p) {
    if (!p.items.some(i => i.s.trim() === 'Placements' && i.y < 80)) return null;
    let head = p.items.filter(i => i.y > 80 && i.y < 150);
    if (!head.some(i => /^(Image|Product)$/.test(i.s.trim()))) return null;
    const sup = head.find(i => i.s.trim() === 'Supplier');
    const tops = head.filter(i => /^Color( Speci.*)?$/.test(i.s.trim()) && (!sup || i.x > sup.x + 20)).sort((a, b) => a.x - b.x);
    const nameY = tops.length ? Math.min(...tops.map(i => i.y)) : 0;
    const row = tops.filter(i => i.y - nameY < 5);
    const colorX = row.length > 1 ? row[0].x - 8 : Infinity;
    const top = Math.min(...head.map(i => i.y));
    const idY = head.filter(i => i.x > colorX && /^(ID|Component ID)$/.test(i.s.trim())).map(i => i.y);
    const headBottom = idY.length ? Math.max(...idY)
      : Math.max(...head.filter(i => i.y <= top + 20 && /^(Image|Product|Material|Code|Comments|Type|Subtype|Part #|Description|Measurement|Qty|UOM|Locations|Placement|Development|Supplier)$/.test(i.s.trim())).map(i => i.y));
    // heading fragments that overlap horizontally belong to one column
    const parts = head.filter(i => i.x < colorX && i.y <= headBottom + 2).sort((a, b) => a.x - b.x), groups = [];
    for (const it of parts) {
      const g = groups[groups.length - 1];
      if (g && it.x < g.end - 0.5) { g.items.push(it); g.end = Math.max(g.end, it.x + it.w); }
      else groups.push({ x: it.x, end: it.x + it.w, items: [it] });
    }
    const cols = [], unknown = [];
    for (const g of groups) {
      const text = cellText(g.items), word = text.toLowerCase().replace(/[^a-z#]/g, '');
      const hit = HEADINGS.find(([, re]) => re.test(word));
      if (!hit) unknown.push(text);
      cols.push({ key: hit ? hit[0] : 'other' + cols.length, x: g.x });
    }
    const colorways = [];
    for (let k = 0; k + 1 < row.length; k += 2) {
      const nameX = row[k].x, specX = row[k + 1].x, end = row[k + 2] ? row[k + 2].x - 8 : p.w;
      const title = cellText(head.filter(i => i.y < nameY - 8 && i.x >= nameX - 8 && i.x < end));
      const n = k / 2;
      cols.push({ key: 'c' + n + 'name', x: nameX }, { key: 'c' + n + 'id', x: specX });
      colorways.push({ n, title });
    }
    cols.sort((a, b) => a.x - b.x);
    const has = k => cols.some(c => c.key === k);
    const hasLeft = has('code') || has('legacy'), hasRight = has('devType');
    if (!hasLeft && !colorways.length) return null;
    const product = cols.find(c => c.key === 'product');
    const firstData = cols.find(c => c.key !== 'image' && !/^c\d/.test(c.key));
    return { cols, colorways, headBottom, productX: product ? product.x : null, catX: (product || firstData || cols[0]).x, hasLeft, hasRight, unknown };
  }

  // `given` = row positions taken from the item page, for continuation pages that have no Product column
  function bomRows(p, C, given) {
    const f = footer(p.items);
    const bottom = f ? f.y - 5 : p.h - 20;
    const colOf = x => { let k = null; for (const c of C.cols) if (x >= c.x - 5) k = c.key; return k; };
    const body = p.items.filter(i => i.y > C.headBottom + 6 && i.y < bottom);
    const cats = body.filter(i => i.x < C.catX - 40 && /\(\d+\)\s*$/.test(i.s));
    let starts = given;
    if (C.productX !== null) {
      starts = [];
      let last = -99;
      for (const i of body.filter(i => colOf(i.x) === 'product').sort((a, b) => a.y - b.y)) { if (i.y - last > 13) starts.push(i.y); last = Math.max(last, i.y); }
    }
    const lastCat = [...cats].sort((a, b) => b.y - a.y)[0];
    return (starts || []).map((y, n) => {
      const y1 = n + 1 < starts.length ? starts[n + 1] - 6 : bottom;
      const cells = {};
      for (const i of body) {
        if (i.y < y - 6 || i.y >= y1 || cats.includes(i)) continue;
        const k = colOf(i.x); if (k) (cells[k] = cells[k] || []).push(i);
      }
      const row = { y };
      for (const k in cells) row[k] = cellText(cells[k]);
      const cat = cats.filter(c => c.y < y).sort((a, b) => b.y - a.y)[0];
      row.category = cat ? cat.s.replace(/\s*\(\d+\)\s*$/, '') : null;
      row.trailingCat = lastCat ? lastCat.s.replace(/\s*\(\d+\)\s*$/, '') : null;
      return row;
    });
  }

  function parseBom(pages, style, warn) {
    // pages showing the same "Displaying a - b" range are one table cut sideways
    const sets = [];
    for (let n = 0; n < pages.length; n++) {
      let p = pages[n];
      const C = bomColumns(p); if (!C) continue;
      // a very tall row can run over to the next page: that page holds only the rest of the text and the "Displaying" line
      const next = pages[n + 1];
      if (!range(p.items) && next && range(next.items) && !next.items.some(i => i.s.trim() === 'Placements' && i.y < 80)) {
        const f = footer(next.items);
        p = { ...p, h: p.h + next.h, items: [...p.items.filter(i => !/^Page \d+ of \d+$/.test(i.s.trim())),
          ...next.items.filter(i => i.y > 20 && i.y <= f.y).map(i => ({ ...i, y: i.y + p.h }))] };
      }
      const r = range(p.items), prev = sets[sets.length - 1];
      let set = r ? sets.find(s => s.r && s.r.from === r.from && s.r.to === r.to) : null;
      if (!set && !r && !C.hasLeft) set = prev;
      if (!set) sets.push(set = { r, pages: [] });
      set.pages.push({ p, C });
      C.unknown.forEach(u => warn(`Page ${p.n}: BOM column "${u}" is not recognised and was skipped.`));
    }
    const lines = [], norm = s => (s || '').replace(/\W/g, '').toLowerCase().slice(0, 14);
    let total = null, carry = '';
    sets.sort((a, b) => (a.r ? a.r.from : 0) - (b.r ? b.r.from : 0));
    for (const set of sets) {
      if (set.r) total = set.r.of;
      const main = set.pages.find(x => x.C.hasLeft);
      if (!main) { warn(`Page ${set.pages[0].p.n}: color columns without an item table.`); continue; }
      const rows = bomRows(main.p, main.C);
      const expected = set.r ? set.r.to - set.r.from + 1 : rows.length;
      if (rows.length !== expected) warn(`Page ${main.p.n}: ${expected} item rows expected, ${rows.length} read. Check this page by hand.`);
      const extra = set.pages.filter(x => x !== main).map(x => {
        const other = bomRows(x.p, x.C, rows.map(r => r.y));
        if (other.length !== rows.length) warn(`Page ${x.p.n}: ${other.length} rows, but page ${main.p.n} has ${rows.length}. Check the colors by hand.`);
        return { ...x, rows: other };
      });
      const all = [{ ...main, rows }, ...extra];
      rows.forEach((l, k) => {
        if (l.category) carry = l.category;
        const cell = key => { for (const x of all) if (x.rows[k] && x.rows[k][key]) return x.rows[k][key]; return ''; };
        const colors = [], used = [main.p.n];
        let mismatch = false;
        for (const x of all) {
          const r = x.rows[k]; if (!r) continue;
          if (x !== all[0] && r.product && norm(r.product) !== norm(l.product)) { mismatch = true; warn(`BOM line ${lines.length + 1}: item names differ between page ${main.p.n} and ${x.p.n}.`); }
          for (const cw of x.C.colorways) if (!colors.some(c => c.title === cw.title)) {
            colors.push({ title: cw.title, color: r['c' + cw.n + 'name'] || '', id: r['c' + cw.n + 'id'] || '' });
            if (!used.includes(x.p.n)) used.push(x.p.n);
          }
        }
        lines.push({
          no: lines.length + 1, category: carry, code: cell('code'), legacy: cell('legacy'), product: cell('product'),
          matdesc: cell('matdesc'), materialType: cell('mtype'), subtype: cell('subtype'), mainMaterial: !!cell('main'), placement: cell('placement'), locations: cell('locations'), comments: cell('comments'),
          uom: cell('uom'), commonQty: cell('commonQty'), measure: cell('measure'), devType: cell('devType'),
          supplier: cell('supplier'), colors, page: used.join(', '), mismatch
        });
      });
      if (rows.length && rows[0].trailingCat) carry = rows[0].trailingCat;
    }
    if (!lines.length) { warn('No BOM placement table found.'); return { lines: [], total }; }
    const titles = [...new Set(lines.flatMap(l => l.colors.map(c => c.title)))];
    const short = titles.filter(t => lines.some(l => !l.colors.some(c => c.title === t)));
    if (short.length) warn(`Color columns are missing on some BOM lines for: ${short.join(', ')}. Check this file by hand.`);
    if (total && lines.length !== total) warn(`BOM says ${total} lines but ${lines.length} were read.`);
    return { lines, total };
  }

  /* ----- measurement chart ----- */
  function readValue(tokens) {
    if (!tokens.length) return null;
    const t = [...tokens].sort((a, b) => a.x - b.x);
    const neg = t.some(i => i.s.trim() === '-');
    const slash = t.find(i => /[⁄\/]/.test(i.s));
    const digits = t.filter(i => /^[\d.]+$/.test(i.s.trim()));
    let whole = '', num = '', den = '';
    if (slash) {
      const before = digits.filter(i => i.x < slash.x);
      const nIt = before.filter(i => i.y < slash.y - 1).pop() || before[before.length - 1];
      const dIt = digits.filter(i => i.x > slash.x)[0];
      num = nIt ? nIt.s.trim() : ''; den = dIt ? dIt.s.trim() : '';
      whole = before.filter(i => i !== nIt).map(i => i.s.trim()).join('');
    } else whole = digits.map(i => i.s.trim()).join('');
    if (!slash && !whole) return null;
    const text = (neg ? '-' : '') + [whole, slash ? `${num}/${den}` : ''].filter(Boolean).join(' ');
    const bad = !!slash && !(['2', '4', '8', '16', '32'].includes(den) && +num < +den);
    const value = bad ? null : (neg ? -1 : 1) * ((+whole || 0) + (slash ? +num / +den : 0));
    return { text, value, bad };
  }

  function parseMeasurements(pages, warn) {
    const poms = [], sections = []; let sizes = [], total = null, groupName = '', status = '';
    for (const p of pages) {
      const hc = p.items.find(i => i.s.trim() === 'POM Code' && p.items.some(j => j.s.trim() === 'Comment' && Math.abs(j.y - i.y) < 4));
      if (!hc) continue;
      total = totalOf(p.items) || total;
      const st = p.items.find(i => /(Approved|Draft)[-\w]* \d+\/\d+\/\d+/.test(i.s));
      if (st) status = st.s;
      const head = p.items.filter(i => i.y >= hc.y - 6 && i.y <= hc.y + 15);
      const h = re => head.find(i => re.test(i.s.trim()));
      const pomH = head.filter(i => i.s.trim() === 'POM' && i.x > hc.x + 20)[0];
      const com = h(/^Comment$/), crit = h(/^Critical$/), insp = h(/^Inspection$/);
      const tols = head.filter(i => i.s.trim() === 'Tol').sort((a, b) => a.x - b.x);
      const grp = h(/^(Leng|Inse)/);
      const sizeH = head.filter(i => Math.abs(i.y - hc.y) < 4 && i.x > (grp ? grp.x + 8 : insp.x + 30)).sort((a, b) => a.x - b.x);
      if (!sizeH.length || tols.length < 2) { warn(`Page ${p.n}: measurement header not recognised.`); continue; }
      if (grp) groupName = /^Inse/.test(grp.s) ? 'Inseam' : 'Length';
      const centers = sizeH.map(i => i.x + i.w / 2);
      const gap = centers.length > 1 ? centers[1] - centers[0] : 28;
      const names = sizeH.map(i => i.s.trim());
      names.forEach(n => { if (!sizes.includes(n)) sizes.push(n); });
      const f = footer(p.items.filter(i => i.y > hc.y));
      const bottom = f ? f.y - 4 : p.h - 20;
      const codes = p.items.filter(i => i.x < pomH.x - 5 && i.x < hc.x + 25 && i.y > hc.y + 14 && i.y < bottom && /^[A-Z]{1,3}\d{2,4}[A-Z]?$/.test(i.s.trim())).sort((a, b) => a.y - b.y);
      const heads = p.items.filter(i => i.x < hc.x + 15 && i.y > hc.y + 14 && i.y < bottom && !codes.includes(i)).sort((a, b) => a.y - b.y);
      heads.forEach(h2 => sections.push(h2));
      const stops = [...codes, ...heads].map(i => i.y).sort((a, b) => a - b);
      let section = poms.length ? poms[poms.length - 1].nextSection : '';
      const marks = [...codes, ...heads].sort((a, b) => a.y - b.y);
      for (const mk of marks) if (!codes.includes(mk)) { section = clean(mk.s); if (poms.length) poms[poms.length - 1].nextSection = section; } else mk.section = section;
      codes.forEach(c => {
        const nextY = stops.find(y => y > c.y + 2);
        const y0 = c.y - 8, y1 = nextY ? nextY - 8 : bottom;
        const row = p.items.filter(i => i.y >= y0 && i.y < y1);
        const between = (a, b) => row.filter(i => i.x >= a - 3 && i.x < b - 3);
        const tolMinus = readValue(between(tols[0].x, tols[1].x));
        const tolPlus = readValue(between(tols[1].x, insp.x));
        const valuesStart = centers[0] - gap / 2;
        const labels = grp ? row.filter(i => i.x >= grp.x - 4 && i.x + i.w / 2 < valuesStart && /^(R|T|S|P|\d{2})$/.test(i.s.trim())).sort((a, b) => a.y - b.y) : [];
        const subs = labels.length ? labels.map(l => ({ label: l.s.trim(), y: l.y, cells: {} })) : [{ label: '', y: null, cells: {} }];
        for (const i of row) {
          const cx = i.x + i.w / 2;
          if (cx < valuesStart || labels.includes(i)) continue;
          let k = 0; centers.forEach((c2, j) => { if (Math.abs(cx - c2) < Math.abs(cx - centers[k])) k = j; });
          if (Math.abs(cx - centers[k]) > gap / 2 + 1) continue;
          let s = subs[0];
          for (const q of subs) if (q.y !== null && Math.abs(i.y - q.y - 3) < Math.abs(i.y - s.y - 3)) s = q;
          (s.cells[names[k]] = s.cells[names[k]] || []).push(i);
        }
        const rec = {
          code: c.s.trim(), name: cellText(between(pomH.x, com.x)), comment: cellText(between(com.x, crit.x)),
          critical: between(crit.x, tols[0].x).length ? 'Yes' : '', section: c.section || '', nextSection: section,
          tolMinus: tolMinus ? tolMinus.text : '', tolPlus: tolPlus ? tolPlus.text : '', page: p.n,
          rows: subs.map(s => ({ group: s.label, values: Object.fromEntries(Object.entries(s.cells).map(([k, v]) => [k, readValue(v)])) }))
        };
        for (const r of rec.rows) {
          const missing = names.filter(z => !r.values[z]);
          if (missing.length) warn(`POM ${rec.code}${r.group ? ' (' + r.group + ')' : ''}: no value read for ${missing.join(', ')}.`);
          for (const [z, v] of Object.entries(r.values)) if (v && v.bad) warn(`POM ${rec.code}, size ${z}: value "${v.text}" looks cut off in the PDF (page ${p.n}).`);
        }
        poms.push(rec);
      });
    }
    if (!poms.length) warn('No measurement chart found.');
    else if (total && poms.length + sections.length !== total) warn(`Measurement chart lists ${total} rows but ${poms.length} POMs and ${sections.length} headings were read.`);
    return { poms, headings: sections.length, sizes, total, groupName, status };
  }

  /* ----- sizes ----- */
  function validSizes(style, meas) {
    const out = [];
    const re = /(\d+)(?:-(\d+))?\s*[Xx]\s*(\d+)/g; let m;
    while ((m = re.exec(style.sizesText || ''))) for (let w = +m[1]; w <= +(m[2] || m[1]); w += 2) out.push({ size: String(w), group: m[3] });
    if (out.length) return { list: out, type: 'waist', source: 'Style size list' };
    const groups = [...new Set(meas.poms.flatMap(p => p.rows.map(r => r.group)).filter(Boolean))];
    for (const g of (groups.length ? groups : [''])) for (const s of meas.sizes) out.push({ size: s, group: g });
    return { list: out, type: /^\d+$/.test(meas.sizes[0] || '') ? 'waist' : 'alpha', source: 'Measurement chart' };
  }
  const gName = g => g === 'R' ? 'Regular' : g === 'T' ? 'Tall' : g;
  function describeSizes(list, V, order) {
    const groups = [...new Set(list.map(s => s.group))];
    return groups.map(g => {
      const idx = list.filter(s => s.group === g).map(s => order.indexOf(s.size)).sort((a, b) => a - b);
      const runs = [];
      for (const i of idx) { const r = runs[runs.length - 1]; if (r && i === r[1] + 1) r[1] = i; else runs.push([i, i]); }
      const t = runs.map(([a, b]) => a === b ? order[a] : `${order[a]}-${order[b]}`).join(', ');
      if (V.type === 'waist') return g ? `W ${t} x L ${g}` : `W ${t}`;
      return g ? `${gName(g)}: ${t}` : t;
    }).join('; ');
  }

  // For "See Chart" lines, split into one entry per distinct length
  function sizeSplit(line, style) {
    const V = style.valid, order = style.meas.sizes;
    const all = describeSizes(V.list, V, order);
    if (!/see chart/i.test(line.measure)) {
      const m = line.measure.match(/@\s*(.+)$/);
      return [{ sizes: all, length: m ? m[1] : '', note: '' }];
    }
    const key = (line.locations.match(/[A-Za-z]+/) || [''])[0].toLowerCase();
    const zips = style.meas.poms.filter(p => /zipper.*length|length.*zipper/i.test(p.name));
    let cands = zips.filter(p => (p.name + ' ' + p.comment).toLowerCase().includes(key));
    if (!cands.length && key === 'fly') cands = zips.filter(p => /front zipper/i.test(p.name));
    if (!cands.length) return [{ sizes: all, length: 'See Chart', note: 'No matching zipper length POM found. Fill by hand.' }];
    const byInseam = new Map();
    for (const p of cands) { const m = p.comment.match(/(\d{2})\s*["”]?\s*inseam/i); if (m) byInseam.set(m[1], p); }
    if (!byInseam.size && cands.length > 1) return [{ sizes: all, length: 'See Chart', note: `Several POMs match (${cands.map(c => c.code).join(', ')}). Fill by hand.` }];
    const buckets = new Map();
    for (const s of V.list) {
      const p = byInseam.size ? byInseam.get(s.group) : cands[0];
      let v = null;
      if (p) { const r = p.rows.find(r => r.group === s.group) || (p.rows.length === 1 ? p.rows[0] : null); v = r && r.values[s.size]; }
      const k = v && !v.bad ? v.text : 'MISSING';
      if (!buckets.has(k)) buckets.set(k, { list: [], poms: new Set(), value: v ? v.value : 999 });
      buckets.get(k).list.push(s); if (p) buckets.get(k).poms.add(p.code);
    }
    return [...buckets].sort((a, b) => a[1].value - b[1].value).map(([len, b]) => ({
      sizes: describeSizes(b.list, V, order), length: len === 'MISSING' ? 'See Chart' : `${len} In.`,
      note: len === 'MISSING' ? 'Length missing in measurement chart.' : `Length from POM ${[...b.poms].join(', ')}`
    }));
  }

  function parse(pages, fileName) {
    const warnings = []; const warn = m => { if (!warnings.includes(m)) warnings.push(m); };
    const style = { code: '', name: '', season: '', sizeRange: '', sizesText: '', file: fileName, warnings };
    const title = pages.flatMap(p => p.items.filter(i => i.y < 60)).map(i => i.s.match(/^([A-Z]{1,4}\d{2,5}[A-Z]?)\s*-\s*(.+)$/)).find(Boolean);
    if (title) { style.code = title[1]; style.name = title[2]; }
    parseProps(pages, style);
    if (!style.code) throw new Error('This does not look like a Berne Production Spec (no style code found). Scanned image PDFs are not supported.');
    const issue = pages[0].items.filter(i => i.y < 60).map(i => i.s).join(' ').match(/([A-Z][a-z]+ \d{1,2}, \d{4})/);
    style.issued = issue ? issue[1] : '';
    const bom = parseBom(pages, style, warn);
    style.bom = bom.lines; style.bomTotal = bom.total;
    style.meas = parseMeasurements(pages, warn);
    style.valid = validSizes(style, style.meas);
    // colorway codes
    const allCodes = [...new Set(pages.slice(0, 5).flatMap(p => p.items.map(i => i.s.trim())).filter(s => s.startsWith(style.code) && /^[A-Z0-9]+$/.test(s.slice(style.code.length)) && s.length > style.code.length && s.length <= style.code.length + 5))];
    style.cwCode = t => allCodes.find(c => new RegExp(`\\b${c.slice(style.code.length)}\\b`).test(t)) || '';
    return style;
  }

  function materialRows(style) {
    const out = [];
    for (const l of style.bom) {
      const splits = sizeSplit(l, style);
      splits.filter(s => s.note && !s.note.startsWith('Length from')).forEach(s => style.warnings.includes(`BOM line ${l.no}: ${s.note}`) || style.warnings.push(`BOM line ${l.no}: ${s.note}`));
      const used = l.colors.filter(c => c.color || c.id);
      if (!used.length) { const m = `BOM line ${l.no} (${l.code}): no color in any colorway.`; if (!style.warnings.includes(m)) style.warnings.push(m); }
      for (const c of (used.length ? used : [{ title: '', color: '', id: '' }])) {
        const ref = (c.color.match(/\(\s*([A-Z0-9]{8,})\s*\)/) || [])[1] || '';
        const color = c.color.replace(/\(\s*[A-Z0-9]{8,}\s*\)/, '').trim();
        for (const s of splits) {
          const notes = [s.note];
          if (!color) notes.push('Color missing');
          if (l.mismatch) notes.push('Check row pairing in PDF');
          out.push({
            style: style.code, name: style.name, season: style.season, line: l.no, category: l.category, code: l.code, legacy: l.legacy,
            product: l.product, matdesc: l.matdesc, placement: l.placement, locations: l.locations, uom: l.uom,
            qty: /^[\d.]+$/.test(l.commonQty) ? +l.commonQty : l.commonQty, measure: l.measure,
            cwCode: style.cwCode(c.title), cw: c.title, color, colorId: /^\d+$/.test(c.id) ? +c.id : c.id,
            sizes: s.sizes, length: s.length, devType: l.devType, supplier: l.supplier, ref,
            comments: l.comments, note: notes.filter(Boolean).join('; '), page: l.page,
            flag: !color || l.mismatch || s.length === 'See Chart'
          });
        }
      }
    }
    return out;
  }
  return { parse, materialRows, gName };
})();


/* ---------- Berne booking engine ---------- */
  const M_PER_IN = 0.0254, YD_PER_IN = 1 / 36;
  const nk = s => String(s == null ? '' : s).toUpperCase().replace(/[^A-Z0-9]/g, '');
  const r4 = n => Math.round(n * 10000) / 10000;

  async function readPdf(lib, data) {
    const doc = await lib.getDocument({ data, isEvalSupported: false }).promise, pages = [];
    for (let n = 1; n <= doc.numPages; n++) {
      const p = await doc.getPage(n), vp = p.getViewport({ scale: 1 }), tc = await p.getTextContent();
      pages.push({ n, w: vp.width, h: vp.height, items: tc.items.filter(i => i.str && i.str.trim()).map(i => {
        const [x, y] = vp.convertToViewportPoint(i.transform[4], i.transform[5]);
        return { x, y, w: i.width, s: i.str };
      }) });
    }
    return pages;
  }

  /* ----- PO reader: every field is located by its WORDS, never by a fixed cell ----- */
  const normSize = s => nk(s).replace(/^XXXL$/, '3XL').replace(/^XXL$/, '2XL');
  const PO_COLS = [
    ['desc', /STYLEDESCRIPTION|^DESCRIPTION$|ITEMDESCRIPTION/], ['ppc', /PIECESPERCARTON|PCSPERCARTON|PERCARTON|CASEPACK/],
    ['xref', /^STYLE(XREF|CODE|NO)?$/], ['sku', /^SKU/], ['size', /^SIZE(XREF)?$/], ['qty', /^(ORDER)?(QTY|QUANTITY)$/],
    ['hs', /HSCODE/], ['line', /^LINE#?(NO)?$/]
  ];
  const str = v => String(v == null ? '' : v).trim();
  const toNum = v => { const t = str(v).replace(/[,\s]/g, ''); return /^-?\d+(\.\d+)?$/.test(t) ? +t : null; };

  function findHeader(rows) {
    for (let r = 0; r < rows.length; r++) {
      let best = null;
      for (const depth of [2, 1, 3]) {
        const width = Math.max(...rows.slice(r, r + depth).map(x => (x || []).length), 0), cols = {};
        for (let c = 0; c < width; c++) {
          const text = nk(rows.slice(r, r + depth).map(x => str(x && x[c])).join(' '));
          if (!text) continue;
          const hit = PO_COLS.find(([k, re]) => !(k in cols) && re.test(text));
          if (hit) cols[hit[0]] = c;
        }
        if ('desc' in cols && 'qty' in cols && 'size' in cols && (!best || Object.keys(cols).length > Object.keys(best.cols).length)) best = { r, depth, cols };
      }
      if (best) return best;          // the header depth that explains the most columns
    }
    return null;
  }
  function labelValue(rows, re) {
    for (const row of rows) for (let c = 0; c < (row || []).length; c++) {
      if (!re.test(nk(row[c]))) continue;
      for (let d = c + 1; d < row.length; d++) if (str(row[d])) return /:$/.test(str(row[d])) ? '' : str(row[d]);
    }
    return '';
  }
  function parsePo(sheets, fileName) {
    for (const sh of sheets) {
      const H = findHeader(sh.rows); if (!H) continue;
      const top = sh.rows.slice(0, H.r), C = H.cols, lines = [], warnings = [];
      const po = {
        file: fileName, po: labelValue(top, /^PO(NO|NUMBER)?$/), vendor: labelValue(top, /^VENDOR/), origin: labelValue(top, /^COUNTRYOFORIGIN/),
        destination: labelValue(top, /^DESTINATION/), orderDate: labelValue(top, /^ORDERDATE/), shipDate: labelValue(top, /SHIPDATE/), lines, warnings
      };
      if (!po.po) { po.po = fileName; warnings.push(`${fileName}: PO number label not found, file name used instead.`); }
      let block = 0, printed = null;
      for (let r = H.r + H.depth; r < sh.rows.length; r++) {
        const row = sh.rows[r] || [], desc = str(row[C.desc]), qty = toNum(row[C.qty]), size = str(row[C.size]);
        if (row.some(v => /^(GRAND\s*)?TOTAL\b/i.test(str(v)))) {
          const nums = row.map(toNum).filter(v => v !== null);
          printed = qty !== null ? qty : (nums.length ? Math.max(...nums) : null); continue;
        }
        if (desc && size && qty !== null) {
          const token = nk(desc.split(/\s+/)[0]), xref = 'xref' in C ? nk(row[C.xref]) : '';
          const suffix = xref.startsWith(token) ? xref.slice(token.length) : '';
          lines.push({ po: po.po, row: r + 1, no: 'line' in C ? str(row[C.line]) : '', token, suffix, size: normSize(size), sizeText: size, qty, ppc: 'ppc' in C ? toNum(row[C.ppc]) : null, desc });
          block += qty;
        } else if (!desc && !size && qty !== null) {
          if (qty !== block) warnings.push(`PO ${po.po}: subtotal ${qty} at row ${r + 1} differs from the lines read (${block}).`);
          block = 0;
        } else if (qty !== null && qty > 0) warnings.push(`PO ${po.po}: row ${r + 1} has quantity ${qty} but no ${desc ? 'size' : 'style'} - NOT included.`);
      }
      po.total = lines.reduce((a, l) => a + l.qty, 0); po.printed = printed;
      if (printed !== null && printed !== po.total) warnings.push(`PO ${po.po}: printed total ${printed} differs from the lines read (${po.total}).`);
      if (!lines.length) continue;
      return po;
    }
    throw new Error(`${fileName}: no PO table found. A header row with "Style / Description", "Qty" and "Size" is needed.`);
  }

  /* ----- unique items across all tech packs ----- */
  const isZip = l => /zipper|\bBAZ\b|BAZ-/i.test(l.product + ' ' + l.locations);
  const NOT_SUPPLIER = /^(nominated|vendor sourced.*)?$/i;
  function lineKind(l) {
    if (/fabric/i.test(l.category)) return 'input';
    if (/thread/i.test(l.product) || /cone/i.test(l.uom)) return 'input';
    const m = l.measure.match(/(\d+(?:\.\d+)?)\s*@\s*(.+)$/);
    if (m) {
      if (/see chart/i.test(m[2])) return 'chart';
      return isZip(l) ? 'sized' : 'cut';
    }
    return 'piece';
  }
  function inches(text) {
    const m = String(text).match(/(\d+)?\s*(?:(\d+)\s*\/\s*(\d+))?\s*(?:in|")/i);
    if (!m || (!m[1] && !m[2])) return null;
    return (+m[1] || 0) + (m[2] ? +m[2] / +m[3] : 0);
  }
  // default per-garment consumption read from the tech pack; null = the tech pack does not give it
  function defaults(l, unit) {
    const kind = lineKind(l);
    if (kind === 'input') return { unit: unit || (/thread/i.test(l.product) ? 'Mtr' : 'Yd'), per: null };
    const m = l.measure.match(/(\d+(?:\.\d+)?)\s*@\s*(.+)$/);
    if (kind === 'cut') {
      const len = inches(m[2]), u = unit || 'Mtr';
      return { unit: u, per: len === null ? null : Math.round(+m[1] * len * (u === 'Yd' ? YD_PER_IN : M_PER_IN) * 1e6) / 1e6 };
    }
    if (kind === 'chart' || kind === 'sized') return { unit: unit || 'Pcs', per: +m[1] };
    const q = /^[\d.]+$/.test(l.commonQty) ? +l.commonQty : null;
    return { unit: unit || (/set/i.test(l.product) && /snap set/i.test(l.product) ? 'Set' : 'Pcs'), per: q || null };
  }
  const lineKey = (st, l) => `${st.code}|${l.no}|${l.code}`;
  /* Material Code and Legacy Part # are single values. Anything else found in those cells belongs to the next column. */
  const isLegacy = t => /^\d{1,3}(\.\d{1,5})?[A-Z]?$/.test(t);
  function tidyCodes(style) {
    for (const l of style.bom) {
      const before = [l.code, l.legacy].join('|'), extra = [];
      const c = str(l.code).split(/\s+/).filter(Boolean), g = str(l.legacy).split(/\s+/).filter(Boolean);
      l.code = c.shift() || '';
      const all = [...c, ...g], at = all.findIndex(isLegacy);
      l.legacy = at < 0 ? '' : all.splice(at, 1)[0];
      extra.push(...all);
      if (!l.legacy && /^\d{1,3}\.\d{1,5}(\s|$)/.test(str(l.matdesc))) { const m = str(l.matdesc).split(/\s+/); l.legacy = m.shift(); l.matdesc = m.join(' '); }
      if (extra.length) l.matdesc = [...extra, str(l.matdesc)].filter(Boolean).join(' ');
      if ([l.code, l.legacy].join('|') !== before) style.warnings.push(`BOM line ${l.no}: Material Code / Legacy Part # was mixed with the next column. Read as "${l.code}" / "${l.legacy}" - please check the PDF (page ${l.page}).`);
      if (!/^[A-Z]{0,4}-?\d+[A-Z]?$/i.test(l.code)) style.warnings.push(`BOM line ${l.no}: unusual Material Code "${l.code}" - please check the PDF (page ${l.page}).`);
    }
    return style;
  }
  const parse = (pages, file) => tidyCodes(SpecParser.parse(pages, file));
  const itemName = l => [l.product, l.matdesc].map(str).filter(Boolean).join(' ');
  // The tech pack has no "sub type" column, so it is read from the words of the product name. First match wins.
  const SUB_TYPES = [['Thread', /^thread/], ['Polybag', /^poly ?bag/], ['Woven Label', /label.*(woven|damask)|(woven|damask).*label/], ['Hang Tag', /hang ?tag|feature tag|waist tag/],
    ['Sticker', /sticker/], ['Label', /label/], ['Screen Print', /screen print/], ['Tag Fastener', /fastener|tag tack/], ['Hanger', /^hanger/], ['Desiccant', /silica|desiccant/],
    ['Zipper Pull', /zipper pull/], ['Zipper', /zipper|\bbaz\b|baz-/], ['Hook & Loop', /velcro/], ['Seam Seal Tape', /seam seal/], ['Other', /stopper|toggle|eyelet|washer|tissue|plastic loop/],
    ['Cording', /^cord\b/], ['Elastic', /elastic/], ['Webbing/ Ribbon', /woven tape|webbing|ribbon/], ['Tape', /tape/], ['Snap', /snap/], ['Button', /button/],
    ['Rivet', /rivet/], ['Buckle', /buckle/], ['Slider / Rings', /slider/], ['Collar Stay', /collar stay/],
    ['Quilt Pattern', /box quilt/], ['Non-Woven/ Interlining', /polyfil|insulation|stabilizer|interlining/], ['Knit', /rib knit|tricot/],
    ['Woven', /duck|twill|taffeta|oxford|corduroy|^nylon/]];
  /* Item colors of one BOM line among the PO colorways: each can have its own consumption, wastage and supplier
     (fabric from another mill has another cuttable width). Key = the item color text of the BOM line. */
  function colorRows(st, l, mine, withAll) {
    const rows = new Map();
    for (const p of mine) {
      const cw = colorFor(st, l, p), key = nk(cw.color);
      if (!rows.has(key)) rows.set(key, { key, color: cw.color.replace(/\(\s*[A-Z0-9]{8,}\s*\)/, '').trim() || '(no item color)', ref: (cw.color.match(/\(\s*([A-Z0-9]{8,})\s*\)/) || [])[1] || '', garments: new Set(), qty: 0 });
      const r = rows.get(key); r.garments.add(cw.title); r.qty += p.qty;
    }
    // withAll: also the tech pack colors of this BOM line that the PO does not order (qty 0), so every color can be typed
    if (withAll) for (const c of l.colors || []) {
      const key = nk(c.color);
      if (!rows.has(key)) rows.set(key, { key, color: c.color.replace(/\(\s*[A-Z0-9]{8,}\s*\)/, '').trim() || '(no item color)', ref: (c.color.match(/\(\s*([A-Z0-9]{8,})\s*\)/) || [])[1] || '', garments: new Set([c.title]), qty: 0, notOnPo: true });
    }
    return [...rows.values()].sort((a, b) => a.color.localeCompare(b.color));
  }
  // labels whose wording / measurement changes with the garment size are booked size wise
  const bySize = l => /neck label/i.test(l.product);
  const wordSubType = l => (SUB_TYPES.find(([, re]) => re.test(l.product.toLowerCase())) || [''])[0];
  const cleanSub = t => str(t).replace(/-\s+/g, '-').replace(/\/(?=\S)/g, '/ ').replace(/\s+/g, ' ');
  const subType = l => cleanSub(l.subtype) || wordSubType(l);

  function uniqueItems(styles) {
    const map = new Map(), warns = [];
    for (const st of styles) for (const l of st.bom) {
      const key = nk(l.code) || nk(l.product);
      let it = map.get(key);
      if (!it) map.set(key, it = { key, code: l.code, legacy: l.legacy, name: itemName(l), type: l.category, subType: subType(l), locations: [], uses: [], styles: [], supplier: '' });
      else if (nk(it.name) !== nk(itemName(l))) warns.push(`Item code ${l.code} has different names: "${it.name}" and "${itemName(l)}" (${st.code}). Listed as one item, booked on separate rows.`);
      it.uses.push({ key: lineKey(st, l), style: st, line: l, kind: lineKind(l) });
      if (!it.styles.includes(st.code)) it.styles.push(st.code);
      if (l.locations && !it.locations.includes(l.locations)) it.locations.push(l.locations);
      if (!it.supplier && !NOT_SUPPLIER.test(l.supplier.trim())) it.supplier = l.supplier.replace(/\d{4}\s*-\s*\d{4}|\(.*?\)/g, '').trim();
    }
    // "Material Subtype" from the tech pack wins; an item from a pack without that column takes it from a pack that has it
    for (const it of map.values()) { const u = it.uses.find(u => str(u.line.subtype)); if (u) it.subType = cleanSub(u.line.subtype); }
    return { items: [...map.values()], warns: [...new Set(warns)] };
  }

  function chartLength(st, line, size, group) {
    const words = (line.locations.match(/[A-Za-z]+/g) || ['']).map(w => w.toLowerCase().replace(/s$/, ''));
    const zips = st.meas.poms.filter(p => /zipper.*length|length.*zipper/i.test(p.name));
    const find = w => zips.filter(p => new RegExp(`\\b${w}`).test((p.name + ' ' + p.comment).toLowerCase()));
    const word = words[0];
    let c = word ? find(word) : [];
    if (!c.length && words.includes('front') && !words.includes('pocket')) c = find('front');     // e.g. "Center Front"

    if (!c.length && word === 'fly') c = zips.filter(p => /front zipper/i.test(p.name));
    const byInseam = new Map();
    for (const p of c) { const m = p.comment.match(/(\d{2})\s*["”]?\s*inseam/i); if (m) byInseam.set(m[1], p); }
    const at = (p, g) => {
      const row = p.rows.find(r => r.group === g) || (p.rows.length === 1 ? p.rows[0] : null);
      const v = row && row.values[Object.keys(row.values).find(z => normSize(z) === size)];
      return v && !v.bad ? { text: `${fmtIn(v.value)} In.`, value: v.value, pom: p.code } : null;
    };
    if (byInseam.size && byInseam.has(group)) return at(byInseam.get(group), group);
    if (!byInseam.size && c.length === 1) return at(c[0], group);
    // waist x inseam size whose inseam has no row of its own: the waist column is used when every row agrees
    const all = c.map(p => at(p, group)).filter(Boolean);
    return all.length === c.length && all.length && all.every(x => x.value === all[0].value) ? all[0] : null;
  }
  // 6.5 -> "6 1/2" (sixteenths), the way the tech pack writes it
  function fmtIn(v) {
    const w = Math.floor(v + 1e-9), f = Math.round((v - w) * 16);
    if (f === 16) return String(w + 1);
    if (!f) return String(w);
    let n = f, d = 16; while (n % 2 === 0) { n /= 2; d /= 2; }
    return `${w ? w + ' ' : ''}${n}/${d}`;
  }
  // "7", "7.5", "6 1/2", '6 1/2"', "7 in" -> inches, or null
  function parseLen(t) {
    const m = String(t == null ? '' : t).trim().match(/^(\d+(?:\.\d+)?)?\s*(?:(\d+)\s*\/\s*(\d+))?\s*(?:in\.?|inch(?:es)?|"|”|'')?$/i);
    if (!m || (!m[1] && !m[2])) return null;
    const v = (+m[1] || 0) + (m[2] ? +m[2] / +m[3] : 0);
    return v > 0 ? v : null;
  }
  /* Zipper lengths by garment size for one BOM line.
     Tech pack length per PO size; the key is what a user-typed length belongs to: the waist for waist x inseam sizes
     (when every inseam of that waist has the same length), otherwise the full size. */
  function zipSizes(st, l, mine) {
    const kind = lineKind(l), m = l.measure.match(/(\d+(?:\.\d+)?)\s*@\s*(.+)$/), list = [];
    for (const p of mine) {
      let tech = null;
      if (kind === 'chart') tech = p.sz.group === null ? null : chartLength(st, l, p.sz.size, p.sz.group);
      else if (kind === 'sized' && m && inches(m[2]) !== null) tech = { value: inches(m[2]), text: `${fmtIn(inches(m[2]))} In.` };
      list.push({ p, tech });
    }
    const byWaist = new Map();
    for (const e of list) if (e.p.sz.wi) { const k = e.p.sz.size; byWaist.set(k, [...(byWaist.get(k) || []), e]); }
    const rows = new Map(), of = new Map();
    for (const e of list) {
      const sz = e.p.sz, same = sz.wi && new Set(byWaist.get(sz.size).map(x => x.tech ? x.tech.value : 'x')).size === 1;
      const key = same ? sz.size : sz.label, label = same ? `Waist ${sz.size}` : sz.label;
      let r = rows.get(key);
      if (!r) rows.set(key, r = { key, label, sizes: new Set(), qty: 0, tech: e.tech, sort: sz.sort, waist: sz.wi ? +sz.size : 0 });
      r.sizes.add(sz.label); r.qty += e.p.qty; of.set(e.p, r);
    }
    return { rows: [...rows.values()].sort((a, b) => a.waist - b.waist || a.sort - b.sort), of };
  }
  // the length used for one PO line: typed length for its size, else tech pack, else the single typed length
  function lengthFor(zs, p, ov) {
    const r = zs.of.get(p), typed = ov && ov.lengths && r && ov.lengths[r.key];
    const v = parseLen(typed);
    if (v !== null) return { text: `${fmtIn(v)} In.`, value: v, changed: !r.tech || Math.abs(r.tech.value - v) > 1e-9, tech: r.tech, typed: true };
    if (r && r.tech) return { text: r.tech.text, value: r.tech.value, tech: r.tech };
    const one = ov && parseLen(ov.length);
    return one !== null && one !== undefined ? { text: `${fmtIn(one)} In.`, value: one, typed: true, changed: true } : null;
  }

  // PO size + X-ref suffix -> size and group of a tech pack
  function resolveSize(st, pl) {
    const w = pl.sizeText.toUpperCase().match(/^\s*(\d{2,3})\s*[X×*\/]\s*(\d{2})\s*$/);   // waist x inseam, e.g. 32X28
    let size, group;
    if (w) { size = w[1]; group = w[2]; }
    else {
      size = pl.size;
      const groups = [...new Set(st.valid.list.map(v => v.group))].filter(Boolean);
      group = !groups.length ? '' : groups.includes(pl.suffix) ? pl.suffix : null;
    }
    const inChart = st.meas.sizes.some(z => normSize(z) === normSize(size));
    const listed = st.valid.list.some(v => normSize(v.size) === normSize(size) && v.group === group);
    const label = w ? `${size}X${group}` : `${pl.sizeText}${group ? ' ' + (group === 'R' ? 'Regular' : group === 'T' ? 'Tall' : group) : ''}`;
    const order = (st.meas.sizes.findIndex(z => normSize(z) === normSize(size)) + 1) || 999;
    return { size: normSize(size), group, label, inChart, listed, wi: !!w, sort: (w ? +group : group === 'T' ? 2 : 1) * 1000 + order };
  }

  // match every PO line to a tech pack style + colorway
  function matchOrders(styles, pos) {
    const matched = [], warns = [], missing = new Map();
    for (const po of pos) for (const pl of po.lines) {
      const st = styles.filter(s => pl.token.startsWith(nk(s.code))).sort((a, b) => b.code.length - a.code.length)
        .find(s => s.bom.some(l => l.colors.some(c => nk(s.cwCode(c.title)) === pl.token)));
      if (!st) {
        const base = styles.find(s => pl.token.startsWith(nk(s.code)) && /^[A-Z]{0,4}$/.test(pl.token.slice(nk(s.code).length)));
        const k = `${po.po}|${pl.token}`, m = missing.get(k) || { po: po.po, token: pl.token, qty: 0, why: base ? `colorway is not in the ${base.code} BOM` : 'no tech pack uploaded' };
        m.qty += pl.qty; missing.set(k, m); continue;
      }
      const sz = resolveSize(st, pl);
      if (sz.group === null) warns.push(`PO ${pl.po} line ${pl.no} ${pl.token} size ${pl.sizeText}: length (Regular/Tall) cannot be told from the style X-ref "${pl.token}${pl.suffix}". Zipper length and size need checking.`);
      else if (!sz.inChart) warns.push(`PO ${pl.po} line ${pl.no} ${pl.token} size ${sz.label}: size is not in the measurement chart.`);
      else if (!sz.listed) warns.push(`PO ${pl.po} line ${pl.no} ${pl.token} size ${sz.label} (${pl.qty} pcs): not in the tech pack size list. It is booked, please confirm with Berne.`);
      matched.push({ ...pl, style: st, sz });
    }
    for (const m of missing.values()) warns.push(`PO ${m.po} ${m.token}: ${m.qty} pcs NOT booked - ${m.why}.`);
    return { matched, warns };
  }

  /* ----- booking ----- */
  // colour of this BOM line for the colorway of a PO line; undefined = the line is not used in that colorway
  const colorFor = (st, line, p) => line.colors.find(c => nk(st.cwCode(c.title)) === p.token && (c.color || c.id));
  const isUsed = (use, matched) => matched.some(p => p.style === use.style && colorFor(use.style, use.line, p));

  // Detail rows: one per PO / colorway / BOM line / garment size. Rounding happens only after combining.
  // opt: {keys:[item keys], cons:{lineKey:{per,unit,waste}}, supplier:{itemKey:name}, subType:{itemKey:name}, waste}
  function createBooking(styles, pos, opt) {
    const U = uniqueItems(styles), M = matchOrders(styles, pos), warns = [...M.warns], rows = [];
    const chosen = U.items.filter(i => opt.keys.includes(i.key));
    for (const it of chosen) {
      const before = rows.length, missing = [];
      for (const u of it.uses) {
        const { style: st, line: l } = u, mine = M.matched.filter(p => p.style === st && colorFor(st, l, p));
        if (!mine.length) continue;
        const ov = (opt.cons || {})[u.key] || {}, d = defaults(l, ov.unit);
        const has = v => v !== undefined && v !== '' && v !== null && !isNaN(+v);
        const basePer = has(ov.per) ? +ov.per : d.per, baseWaste = has(ov.waste) ? +ov.waste : +opt.waste || 0;
        const colOv = p => (ov.colors || {})[nk(colorFor(st, l, p).color)] || {};
        const perOf = p => has(colOv(p).per) ? +colOv(p).per : basePer, wasteOf = p => has(colOv(p).waste) ? +colOv(p).waste : baseWaste;
        const noPer = mine.filter(p => !(perOf(p) > 0));
        if (noPer.length === mine.length) { missing.push(`${st.code} line ${l.no}`); continue; }
        if (noPer.length) warns.push(`${st.code} item ${l.code} (${l.locations}): consumption missing for color ${[...new Set(noPer.map(p => colorFor(st, l, p).color.replace(/\(\s*[A-Z0-9]{8,}\s*\)/, '').trim()))].join(', ')} - not booked. Type it under "By color" in step 2.`);
        const mineAll = mine; mine.splice(0, mine.length, ...mineAll.filter(p => perOf(p) > 0));
        const agg = new Map(), zs = u.kind === 'chart' || u.kind === 'sized' ? zipSizes(st, l, mine) : null, noLen = new Set();
        for (const p of mine) {
          const cw = colorFor(st, l, p);
          let itemSize = '', note = [], lenSort = 0;
          if (zs) {
            const len = lengthFor(zs, p, ov);
            if (len) {
              itemSize = len.text; lenSort = len.value;
              if (len.typed && len.changed) note.push(len.tech ? `Length typed by user (tech pack ${len.tech.text})` : 'Length typed by user');
            } else { itemSize = 'CHECK'; note.push('Length not found in measurement chart'); noLen.add(zs.of.get(p).label); }
          } else if (u.kind === 'cut') {
            itemSize = (l.measure.match(/@\s*(.+)$/) || [])[1] || '';
            lenSort = inches(itemSize) || 0;
          } else if (bySize(l)) { itemSize = p.sz.label; lenSort = p.sz.sort; }
          if (!p.sz.listed) note.push(`${p.sz.label}: size not in tech pack size list`);
          const ref = (cw.color.match(/\(\s*([A-Z0-9]{8,})\s*\)/) || [])[1] || '';
          const color = cw.color.replace(/\(\s*[A-Z0-9]{8,}\s*\)/, '').trim();
          if (!color) note.push('Item color missing in BOM');
          const per = perOf(p), waste = wasteOf(p), sup = has(colOv(p).supplier) || str(colOv(p).supplier) ? str(colOv(p).supplier) : (opt.supplier || {})[it.key] ?? it.supplier;
          const k = [p.po, p.token, p.sz.label, itemSize, per, waste, sup].join('|');
          let a = agg.get(k);
          if (!a) agg.set(k, a = {
            'PO No': p.po, 'Style': st.code, 'Style name': st.name, 'Garment color': cw.title, 'Colorway code': p.token, 'Garment size': p.sz.label,
            'Item code': l.code, 'Legacy Part #': l.legacy, 'Item name': itemName(l), 'Type': l.category, 'Sub type': (opt.subType || {})[it.key] ?? it.subType,
            'Location': l.locations, 'BOM line': l.no, 'Supplier': sup, 'Supplier ref': ref, 'Item color': color, 'Color ID': cw.id,
            'Item size / length': itemSize, 'GMT qty': 0, 'Consumption': per, 'Wastage %': waste, 'Unit': d.unit,
            _item: it.key, _use: u.key, _notes: new Set(), _sort: p.sz.sort, _len: lenSort, _qty: new Map()
          });
          a['GMT qty'] += p.qty; a._qty.set(`${p.po}|${p.row}`, p.qty); note.forEach(n => a._notes.add(n));
        }
        if (noLen.size) warns.push(`${st.code} item ${l.code} (${l.locations}): zipper length missing for ${[...noLen].join(', ')}. Booked as "CHECK" - type the lengths in step 2.`);
        for (const a of agg.values()) {
          a['Required'] = r4(a['GMT qty'] * a.Consumption * (1 + a['Wastage %'] / 100)); a['Remarks'] = [...a._notes].join('; ');
          rows.push(a);
        }
      }
      if (missing.length) warns.push(`NOT booked, consumption missing: ${it.code} ${it.name} (${missing.join(', ')}).`);
      else if (rows.length === before) warns.push(`Item ${it.code} "${it.name}": no booking rows (no matching PO quantity, color or consumption).`);
    }
    const order = new Map(chosen.map((c, i) => [c.key, i]));
    rows.sort((a, b) => order.get(a._item) - order.get(b._item) || a['PO No'].localeCompare(b['PO No']) || a.Style.localeCompare(b.Style) ||
      a['Colorway code'].localeCompare(b['Colorway code']) || a['BOM line'] - b['BOM line'] || a._sort - b._sort || a._len - b._len);
    return { rows, warns: [...new Set(warns)], matched: M.matched };
  }

  // garments covered, each PO line counted once
  function garmentQty(rows) {
    const m = new Map();
    for (const r of rows) for (const [k, q] of r._qty) m.set(k, q);
    return [...m.values()].reduce((a, b) => a + b, 0);
  }

  /* Booking rows: the same item with the same item color and item size / length is booked together,
     across garment sizes, colorways, styles and POs. Required = sum of (garment qty x consumption).
     opt: {roundPcs, roundLen} */
  function combine(rows, opt) {
    const m = new Map(), uniq = a => [...new Set(a)];
    for (const r of rows) {
      const k = [r._item, nk(r['Item name']), nk(r['Item color']), r['Color ID'], r['Item size / length'], r.Unit, nk(r.Supplier)].join('|');
      if (!m.has(k)) m.set(k, []);
      m.get(k).push(r);
    }
    const items = uniq(rows.map(r => r._item));
    return [...m.values()].map(g => {
      const f = g[0], all = c => uniq(g.map(r => r[c]).filter(v => v !== ''));
      const per = new Map();                        // consumption per garment of each style: sum over its BOM lines
      for (const r of g) { if (!per.has(r.Style)) per.set(r.Style, new Map()); per.get(r.Style).set(r._use, r.Consumption); }
      const each = [...per].map(([s, u]) => [s, Math.round([...u.values()].reduce((a, b) => a + b, 0) * 1e6) / 1e6]);
      const step = (f.Unit === 'Mtr' || f.Unit === 'Yd' ? +opt.roundLen : +opt.roundPcs) || 1;
      const req = r4(g.reduce((a, r) => a + r.Required, 0));
      return {
        'Item code': f['Item code'], 'Legacy Part #': f['Legacy Part #'], 'Item name': f['Item name'], 'Type': f.Type, 'Sub type': f['Sub type'],
        'Location': all('Location').join(' | '), 'Supplier': f.Supplier, 'Supplier ref': all('Supplier ref').join(' / '), 'Item color': f['Item color'], 'Color ID': f['Color ID'],
        'Item size / length': f['Item size / length'], 'GMT qty': garmentQty(g),
        'Consumption / GMT': uniq(each.map(e => e[1])).length === 1 ? each[0][1] : each.map(e => `${e[0]}: ${e[1]}`).join('; '),
        'Required': req, 'Book qty': r4(Math.ceil(req / step - 1e-7) * step), 'Unit': f.Unit,
        'Styles': all('Style').join(', '), 'Garment colors': all('Garment color').join(', '),
        'Garment sizes': uniq([...g].sort((a, b) => a._sort - b._sort).map(r => r['Garment size'])).join(', '),
        'PO No': all('PO No').join(', '), 'Remarks': uniq([...g.flatMap(r => [...r._notes]), ...(all('Supplier ref').length > 1 ? ['Different supplier refs combined'] : [])]).join('; '),
        _item: f._item, _len: f._len, _rows: g
      };
    }).sort((a, b) => items.indexOf(a._item) - items.indexOf(b._item) || a['Item color'].localeCompare(b['Item color']) || a._len - b._len ||
      a.Styles.localeCompare(b.Styles) || a['Garment colors'].localeCompare(b['Garment colors']));
  }

  const COLS = ['PO No', 'Item code', 'Legacy Part #', 'Item name', 'Type', 'Sub type', 'Location', 'Styles', 'Garment colors', 'Garment sizes', 'Item color', 'Color ID', 'Item size / length', 'GMT qty', 'Consumption / GMT', 'Required', 'Book qty', 'Unit', 'Supplier', 'Supplier ref', 'Remarks'];
  const DETAIL_COLS = ['PO No', 'Item code', 'Legacy Part #', 'Item name', 'Type', 'Sub type', 'Location', 'Style', 'Style name', 'Garment color', 'Colorway code', 'Garment size', 'BOM line', 'Item color', 'Color ID', 'Item size / length', 'GMT qty', 'Consumption', 'Wastage %', 'Required', 'Unit', 'Supplier', 'Supplier ref', 'Remarks'];

  /* ----- Excel export (self-contained .xlsx writer, no external library) ----- */
  const xesc = s => String(s).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const colName = n => { let s = ''; n++; while (n) { n--; s = String.fromCharCode(65 + n % 26) + s; n = Math.floor(n / 26); } return s; };
  const CRC = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xEDB88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
  const crc32 = b => { let c = 0xFFFFFFFF; for (const x of b) c = CRC[(c ^ x) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  function zip(files) {
    const enc = new TextEncoder(), parts = [], dir = []; let off = 0;
    const rec = (len, fill) => { const b = new Uint8Array(len); fill(new DataView(b.buffer)); return b; };
    for (const [name, text] of files) {
      const n = enc.encode(name), d = enc.encode(text), crc = crc32(d);
      const local = rec(30, v => { v.setUint32(0, 0x04034b50, true); v.setUint16(4, 20, true); v.setUint16(12, 33, true); v.setUint32(14, crc, true); v.setUint32(18, d.length, true); v.setUint32(22, d.length, true); v.setUint16(26, n.length, true); });
      dir.push(rec(46, v => { v.setUint32(0, 0x02014b50, true); v.setUint16(4, 20, true); v.setUint16(6, 20, true); v.setUint16(14, 33, true); v.setUint32(16, crc, true); v.setUint32(20, d.length, true); v.setUint32(24, d.length, true); v.setUint16(28, n.length, true); v.setUint32(42, off, true); }), n);
      parts.push(local, n, d); off += 30 + n.length + d.length;
    }
    const size = dir.reduce((a, b) => a + b.length, 0);
    const end = rec(22, v => { v.setUint32(0, 0x06054b50, true); v.setUint16(8, files.length, true); v.setUint16(10, files.length, true); v.setUint32(12, size, true); v.setUint32(16, off, true); });
    const all = [...parts, ...dir, end], out = new Uint8Array(all.reduce((a, b) => a + b.length, 0));
    let p = 0; for (const b of all) { out.set(b, p); p += b.length; }
    return out;
  }
  // styles: 0 normal, 1 header, 2 cell, 3 flagged, 4 subtotal, 5 title, 6 defect, 7 ok
  const STYLES = '<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="4"><font><sz val="10"/><name val="Calibri"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="10"/><name val="Calibri"/></font><font><b/><sz val="14"/><name val="Calibri"/></font></fonts><fills count="7"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F3864"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFE699"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD9E2F3"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF8CBC7"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE2EFDA"/></patternFill></fill></fills><borders count="2"><border/><border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom></border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="8"><xf/><xf fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf><xf borderId="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf><xf fillId="3" borderId="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf><xf fontId="2" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1"/><xf fontId="3" applyFont="1"/><xf fontId="2" fillId="5" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf><xf fillId="6" borderId="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  function sheetXml(sh) {
    const data = sh.rows.map((r, i) => `<row r="${i + 1}">` + r.map((c, j) => {
      const ref = colName(j) + (i + 1), s = c.s === undefined ? 2 : c.s;
      if (typeof c.v === 'number' && isFinite(c.v)) return `<c r="${ref}" s="${s}"><v>${c.v}</v></c>`;
      return c.v === '' || c.v == null ? `<c r="${ref}" s="${s}"/>` : `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${xesc(c.v)}</t></is></c>`;
    }).join('') + '</row>').join('');
    const pane = sh.freeze ? `<pane ySplit="${sh.freeze}" topLeftCell="A${sh.freeze + 1}" activePane="bottomLeft" state="frozen"/>` : '';
    return `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="13"/><cols>${sh.widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${data}</sheetData>${sh.filter ? `<autoFilter ref="A${sh.filter}:${colName(sh.widths.length - 1)}${sh.rows.length}"/>` : ''}<pageMargins left="0.25" right="0.25" top="0.4" bottom="0.4" header="0.2" footer="0.2"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>`;
  }
  function writeXlsx(sheets) {
    const X = '<?xml version="1.0" encoding="UTF-8"?>', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
    return zip([
      ['[Content_Types].xml', `${X}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${CT}sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}styles+xml"/>${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT}worksheet+xml"/>`).join('')}</Types>`],
      ['_rels/.rels', `${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
      ['xl/workbook.xml', `${X}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}"><sheets>${sheets.map((s, i) => `<sheet name="${xesc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets><definedNames>${sheets.map((s, i) => s.filter ? `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">'${xesc(s.name)}'!$A$${s.filter}:$${colName(s.widths.length - 1)}$${s.rows.length}</definedName>` : '').join('')}</definedNames></workbook>`],
      ['xl/_rels/workbook.xml.rels', `${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${R}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length + 1}" Type="${R}/styles" Target="styles.xml"/></Relationships>`],
      ['xl/styles.xml', STYLES],
      ...sheets.map((s, i) => [`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s)])
    ]);
  }

  // rows = detail rows to export (already filtered)
  function bookingSheets(rows, styles, pos, warns, opt, date, filterText) {
    const head = cols => cols.map(v => ({ v, s: 1 }));
    const W = { 'Item name': 52, 'Location': 60, 'Style name': 22, 'Remarks': 28, 'Garment sizes': 40, 'Garment size': 13, 'Item color': 16, 'Item size / length': 14, 'Supplier': 16, 'Supplier ref': 15, 'Garment color': 14, 'Garment colors': 18, 'Styles': 14, 'Type': 14, 'Sub type': 12, 'Consumption / GMT': 18, 'PO No': 10 };
    const width = c => W[c] || 10;
    const title = t => [[{ v: t, s: 5 }], [{ v: `Buyer: Berne   |   PO: ${pos.map(p => p.po).join(', ')}   |   Vendor: ${[...new Set(pos.map(p => p.vendor).filter(Boolean))].join(', ')}   |   Latest ship date: ${[...new Set(pos.map(p => p.shipDate).filter(Boolean))].join(', ')}   |   Created: ${date}`, s: 0 }], [{ v: filterText ? `Filtered: ${filterText}` : '', s: 0 }]];
    const body = (list, cols) => list.map(r => cols.map(c => ({ v: r[c], s: r.Remarks ? 3 : 2 })));
    const booked = combine(rows, opt);
    const table = (name, heading, cols, list) => ({ name, rows: [...title(heading), head(cols), ...body(list, cols)], widths: cols.map(width), freeze: 4, filter: 4 });
    const tc = ['Item code', 'Legacy Part #', 'Item name', 'Type', 'Sub type', 'Book qty', 'Unit'], totals = new Map();
    for (const r of booked) { const k = `${r._item}|${r['Item name']}|${r.Unit}`; if (!totals.has(k)) totals.set(k, { ...r, 'Book qty': 0 }); totals.get(k)['Book qty'] = r4(totals.get(k)['Book qty'] + r['Book qty']); }
    const cc = ['Item code', 'Legacy Part #', 'Item name', 'Style', 'BOM line', 'Location', 'Consumption', 'Unit', 'Wastage %'];
    const used = [...new Map(rows.map(r => [r._use, r])).values()];
    const notes = [head(['Check before sending']), ...(warns.length ? warns : ['No warnings.']).map(w => [{ v: w }]), [], head(['Tech packs used']), ...styles.map(st => [{ v: `${st.code} ${st.name} - spec issued ${st.issued} - ${st.file}` }])];
    return [
      table('Booking', 'MATERIAL BOOKING', COLS, booked),
      table('Item Total', 'TOTAL BOOKING QUANTITY BY ITEM', tc, [...totals.values()].map(r => ({ ...r, Remarks: '' }))),
      table('Breakdown', 'BREAKDOWN - style, garment color and garment size wise (not rounded)', DETAIL_COLS, rows),
      { name: 'Consumption', rows: [head(cc), ...body(used.map(r => ({ ...r, Remarks: '' })), cc)], widths: cc.map(width), freeze: 1, filter: 1 },
      { name: 'Notes', rows: notes, widths: [120], freeze: 0 }
    ];
  }

  const api = { nk, normSize, colorFor, lineKind, inches, parse, readPdf, parsePo, uniqueItems, matchOrders, isUsed, createBooking, combine, tidyCodes, itemName, subType, garmentQty, defaults, bySize, colorRows, chartLength, zipSizes, lengthFor, parseLen, fmtIn, bookingSheets, writeXlsx, COLS, DETAIL_COLS };
  if (typeof module !== 'undefined') module.exports = api; else root.Berne = api;
})(typeof self !== 'undefined' ? self : this);
