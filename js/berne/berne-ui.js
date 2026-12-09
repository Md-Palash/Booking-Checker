/* Berne booking screen. Element ids start with "bn" so nothing clashes with the Montbell page. */
(function () {
  const root = document.getElementById("buyer-berne");
  const $ = id => document.getElementById(id);
  const el = (tag, props, ...kids) => { const e = Object.assign(document.createElement(tag), props || {}); kids.forEach(k => k != null && e.append(k)); return e; };
  const fmt = n => (Math.round(n * 100) / 100).toLocaleString("en-US");

  root.innerHTML = `
  <div class="card noprint">
    <div class="bnbar">
      <label>Tech packs (PDF)<input type="file" id="bnft" accept=".pdf" multiple></label>
      <label>Purchase orders (Excel)<input type="file" id="bnfp" accept=".xls,.xlsx" multiple></label>
      <button class="p" id="bnload">Load files</button><span id="bnmsg" class="mu" role="status"></span>
    </div>
    <div class="bnchips" id="bnfiles"></div>
  </div>
  <details class="card noprint bnnotes" id="bnwn" hidden><summary id="bnwt"></summary><ul id="bnwl"></ul></details>
  <div id="bnwork" hidden>
    <div class="bnsteps noprint" role="tablist"><button data-step="1">1. Items</button><button data-step="2">2. Consumption</button><button data-step="3">3. Booking</button></div>
    <section class="card noprint" id="bns1">
      <div class="bnbar"><b id="bnn"></b><button id="bnticked">Show ticked only</button><button id="bnc1">Clear filters</button><button class="p end" id="bnnext">Next: Consumption</button></div>
      <div class="wrap bngrid" id="bng1"></div>
      <datalist id="bnsubs"></datalist>
    </section>
    <section class="card noprint" id="bns2" hidden>
      <div class="bnbar">
        <label>Wastage %<input type="number" id="bnw" value="0" min="0" step="any"></label>
        <label>Round pieces to<input type="number" id="bnrp" value="1" min="1"></label>
        <label>Round metre / yard to<input type="number" id="bnrl" value="1" min="0.01" step="any"></label>
        <span class="mu">Yellow = consumption required</span><button id="bnc2">Clear filters</button>
        <span id="bncm" class="bad" role="status"></span><button class="p end" id="bncr">Create booking</button></div>
      <div class="wrap bngrid" id="bng2"></div>
    </section>
    <section class="card" id="bns3" hidden>
      <div class="bnbar">
        <label class="noprint">View<select id="bnview"><option value="booking">Booking</option><option value="detail">Breakdown by style and size</option></select></label>
        <button class="noprint" id="bnc3">Clear filters</button><button class="noprint" id="bnpr">Print</button><button class="p noprint" id="bnx">Download Excel</button>
        <div class="tot end"><div><label>Garment qty</label><input id="bng" readonly></div></div>
      </div>
      <div class="bnchips" id="bnci"></div>
      <div class="wrap bngrid" id="bng3"></div>
    </section>
  </div>`;

  let styles = [], pos = [], items = [], itemWarns = [], loadWarns = [], result = null, tickedOnly = false, step = 1;
  const selected = new Set();
  const store = { get() { try { return JSON.parse(localStorage.getItem("berne.booking.v1")) || {}; } catch (e) { return {}; } }, set() { try { localStorage.setItem("berne.booking.v1", JSON.stringify({ cons, supplier, subType })); } catch (e) { /* storage blocked: values stay for this visit */ } } };
  const saved = store.get(), cons = saved.cons || {}, supplier = saved.supplier || {}, subType = saved.subType || {};

  function showWarns(list) {
    $("bnwn").hidden = !list.length;
    $("bnwt").textContent = `${list.length} note(s) to check`;
    $("bnwl").replaceChildren(...list.map(w => el("li", { textContent: w })));
  }

  /* ---- spreadsheet style table: sort and filter from the column headings ---- */
  const isFiltered = s => Object.keys(s.f).length > 0 || !!s.sort;
  // does a row pass every column filter (except column "skip")? col.vals(row) = list of values in that cell
  const passes = (row, cols, state, skip) => cols.every(c => c.key === skip || !state.f[c.key] || c.vals(row).some(v => state.f[c.key].has(v)));
  const cmp = (a, b) => String(a).localeCompare(String(b), undefined, { numeric: true });
  const sorted = (rows, cols, state) => {
    const c = state.sort && cols.find(c => c.key === state.sort.key); if (!c) return rows;
    return [...rows].sort((a, b) => cmp(c.vals(a)[0] ?? "", c.vals(b)[0] ?? "") * state.sort.dir);
  };
  let pop = null;
  function closePop() { if (pop) { pop.remove(); pop = null; } }
  document.addEventListener("mousedown", e => { if (pop && !pop.contains(e.target) && !e.target.classList.contains("fb")) closePop(); });
  document.addEventListener("keydown", e => { if (e.key === "Escape") closePop(); });
  window.addEventListener("resize", closePop);

  function openPop(button, col, options, state, redraw) {
    closePop();
    const current = state.f[col.key], ticks = new Map(options.map(o => [o, !current || current.has(o)]));
    const search = el("input", { type: "text", placeholder: "Search" }); search.setAttribute("aria-label", "Search values");
    const list = el("div", { className: "list" });
    const shown = () => options.filter(o => (o || "(Blank)").toLowerCase().includes(search.value.toLowerCase()));
    const all = el("input", { type: "checkbox" });
    function fill() {
      const v = shown(); all.checked = v.every(o => ticks.get(o));
      list.replaceChildren(el("label", null, all, "(Select all)"), ...v.map(o => {
        const b = el("input", { type: "checkbox", checked: ticks.get(o) });
        b.onchange = () => { ticks.set(o, b.checked); all.checked = shown().every(x => ticks.get(x)); };
        return el("label", null, b, el("span", { textContent: o || "(Blank)" }));
      }));
    }
    all.onchange = () => { shown().forEach(o => ticks.set(o, all.checked)); fill(); };
    search.oninput = () => { if (search.value) options.forEach(o => ticks.set(o, false)); shown().forEach(o => ticks.set(o, true)); fill(); };
    const done = () => { closePop(); redraw(); };
    const apply = () => { const on = options.filter(o => ticks.get(o)); if (on.length === options.length) delete state.f[col.key]; else state.f[col.key] = new Set(on); done(); };
    search.onkeydown = e => { if (e.key === "Enter") apply(); };
    pop = el("div", { className: "bnpop" },
      el("div", null, el("button", { textContent: "Sort A to Z", onclick: () => { state.sort = { key: col.key, dir: 1 }; done(); } }), el("button", { textContent: "Sort Z to A", onclick: () => { state.sort = { key: col.key, dir: -1 }; done(); } })),
      search, list,
      el("div", null, el("button", { className: "p", textContent: "OK", onclick: apply }), el("button", { textContent: "Clear filter", onclick: () => { delete state.f[col.key]; done(); } }), el("button", { textContent: "Cancel", onclick: closePop })));
    document.body.append(pop); fill();
    const r = button.getBoundingClientRect();
    pop.style.left = Math.max(8, Math.min(r.right - 270, innerWidth - 278)) + "px";
    pop.style.top = Math.max(8, Math.min(r.bottom + 4, innerHeight - pop.offsetHeight - 8)) + "px";
    search.focus();
  }
  // cols: {key, label, w, vals(row), cell(row) -> node or text, cls, head}. optionRows(key) = rows that supply the filter choices
  function grid(target, cols, rows, state, optionRows, redraw) {
    const keep = [target.scrollLeft, target.scrollTop];
    const head = el("tr", null, ...cols.map(c => {
      if (c.head) return el("th", { className: "chk" }, c.head);
      const b = el("button", { className: "fb" + (state.f[c.key] || (state.sort && state.sort.key === c.key) ? " on" : ""), textContent: state.sort && state.sort.key === c.key ? (state.sort.dir > 0 ? "▲" : "▼") : "▼", title: `Filter ${c.label}` });
      b.setAttribute("aria-label", `Filter ${c.label}`);
      b.onclick = () => openPop(b, c, [...new Set([...optionRows(c.key).flatMap(c.vals), ...(state.f[c.key] || [])])].sort(cmp), state, redraw);
      return el("th", null, c.label, b);
    }));
    const t = el("table", { className: "bnt" }, el("colgroup", null, ...cols.map(c => { const x = el("col"); x.style.width = c.w + "px"; return x; })), head,
      ...rows.map(r => el("tr", null, ...cols.map(c => { const v = c.cell(r); return el("td", { className: typeof c.cls === "function" ? c.cls(r) : c.cls || "" }, v && v.nodeType ? v : String(v ?? "")); }))));
    t.style.width = cols.reduce((a, c) => a + c.w, 0) + "px";
    target.replaceChildren(t); [target.scrollLeft, target.scrollTop] = keep;
  }
  const clamp = text => { const d = el("div", { className: "bnclamp", textContent: text, title: text }); d.onclick = () => d.classList.toggle("open"); return d; };
  const one = v => [String(v ?? "")];
  const WIDTH = { "PO No": 82, "Item code": 80, "Legacy Part #": 92, "Item name": 300, "Type": 118, "Sub type": 112, "Location": 360, "Styles": 90, "Style": 84, "Style name": 150, "Garment colors": 124, "Garment color": 118, "Colorway code": 108, "Garment sizes": 220, "Garment size": 112, "BOM line": 78, "Item color": 120, "Color ID": 78, "Item size / length": 112, "GMT qty": 86, "Consumption / GMT": 130, "Consumption": 112, "Wastage %": 96, "Required": 96, "Book qty": 92, "Unit": 68, "Supplier": 120, "Supplier ref": 130, "Remarks": 220 };

  /* ---- load ---- */
  // PDF reader is the same copy as in the spec extractor (berne-pdf.js, loaded only when needed). Montbell keeps its own.
  let libPromise = null;
  async function loadLib() {
    if (!window.BERNE_PDF) await new Promise((ok, no) => document.head.append(el("script", { src: "js/berne/berne-pdf.js", onload: ok, onerror: () => no(new Error("js/berne/berne-pdf.js not found. Extract the whole zip and keep the folders as they are.")) })));
    const load = k => import(URL.createObjectURL(new Blob([Uint8Array.from(atob(window.BERNE_PDF[k]), c => c.charCodeAt(0))], { type: "text/javascript" })));
    const keepLib = globalThis.pdfjsLib, keepWorker = globalThis.pdfjsWorker;
    try { const worker = await load("worker"); globalThis.pdfjsWorker = worker; return { worker, lib: await load("main") }; }
    finally { globalThis.pdfjsLib = keepLib; globalThis.pdfjsWorker = keepWorker; }
  }
  async function withPdfLib(work) {
    libPromise = libPromise || loadLib().catch(e => { libPromise = null; throw e; });
    const { lib, worker } = await libPromise, keep = globalThis.pdfjsWorker;
    globalThis.pdfjsWorker = worker;
    try { return await work(lib); } finally { globalThis.pdfjsWorker = keep; }
  }

  $("bnload").onclick = async () => {
    const tf = [...$("bnft").files], pf = [...$("bnfp").files];
    if (!tf.length) { $("bnmsg").textContent = "Choose at least one tech pack."; return; }
    $("bnload").disabled = true; $("bnwork").hidden = true; result = null; closePop();
    styles = []; pos = []; loadWarns = []; selected.clear(); tickedOnly = false;
    [itemState, consState, bookState].forEach(reset);
    for (const f of tf) {
      $("bnmsg").textContent = `Reading ${f.name}...`;
      try {
        const st = await withPdfLib(async lib => Berne.parse(await Berne.readPdf(lib, new Uint8Array(await f.arrayBuffer())), f.name));
        if (!st.bom.length) throw new Error("no BOM lines found");
        const old = styles.findIndex(s => s.code === st.code);
        if (old < 0) styles.push(st);
        else {
          const newer = (Date.parse(st.issued) || 0) > (Date.parse(styles[old].issued) || 0);
          loadWarns.push(`${st.code} uploaded twice: using the spec issued ${newer ? st.issued : styles[old].issued}.`);
          if (newer) styles[old] = st;
        }
      } catch (e) { loadWarns.push(`${f.name}: NOT loaded - ${e.message}`); }
    }
    for (const f of pf) {
      $("bnmsg").textContent = `Reading ${f.name}...`;
      try {
        const wb = XLSX.read(new Uint8Array(await f.arrayBuffer()), { type: "array" });
        const po = Berne.parsePo(wb.SheetNames.map(n => ({ name: n, rows: XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: "", raw: false }) })), f.name);
        if (pos.some(p => p.po === po.po)) loadWarns.push(`PO ${po.po} uploaded twice: ${f.name} ignored.`); else pos.push(po);
      } catch (e) { loadWarns.push(`${f.name}: NOT loaded - ${e.message}`); }
    }
    const U = Berne.uniqueItems(styles); items = U.items; itemWarns = U.warns;
    styles.forEach(s => s.warnings.forEach(w => loadWarns.push(`${s.code}: ${w}`)));
    pos.forEach(p => loadWarns.push(...p.warnings));
    const M = Berne.matchOrders(styles, pos);
    showWarns([...loadWarns, ...itemWarns, ...M.warns]);
    $("bnfiles").replaceChildren(
      ...styles.map(s => el("span", { textContent: `${s.code} ${s.name} · ${s.bom.length}/${s.bomTotal || "?"} BOM lines`, title: `Spec issued ${s.issued}` })),
      ...pos.map(p => el("span", { textContent: `PO ${p.po} · ${fmt(M.matched.filter(m => m.po === p.po).reduce((a, m) => a + m.qty, 0))} of ${fmt(p.total)} pcs have a tech pack`, title: p.vendor })));
    $("bnmsg").textContent = pos.length ? "" : "Add a PO to create a booking.";
    $("bnsubs").replaceChildren(...[...new Set(items.map(subOf).filter(Boolean))].sort().map(v => el("option", { value: v })));
    $("bnwork").hidden = !items.length; $("bnload").disabled = false; go(1);
  };

  /* ---- steps ---- */
  function go(n) {
    step = n; closePop();
    [1, 2, 3].forEach(i => $("bns" + i).hidden = i !== n);
    root.querySelectorAll("[data-step]").forEach(b => { b.className = +b.dataset.step === n ? "on" : ""; b.disabled = (b.dataset.step === "2" && !selected.size) || (b.dataset.step === "3" && !result); });
    if (n === 1) showItems(); if (n === 2) showCons(); if (n === 3) showBooking();
  }
  root.querySelectorAll("[data-step]").forEach(b => b.onclick = () => go(+b.dataset.step));
  $("bnnext").onclick = () => go(2);
  const stale = () => { result = null; root.querySelector('[data-step="3"]').disabled = true; };
  const state = () => ({ f: {}, sort: null }), reset = s => { s.f = {}; s.sort = null; };
  const itemState = state(), consState = state(), bookState = state();
  $("bnc1").onclick = () => { reset(itemState); tickedOnly = false; showItems(); };
  $("bnc2").onclick = () => { reset(consState); showCons(); };
  $("bnc3").onclick = () => { reset(bookState); showBooking(); };
  $("bnticked").onclick = () => { tickedOnly = !tickedOnly; showItems(); };

  /* ---- 1. items ---- */
  const supOf = i => supplier[i.key] ?? i.supplier, subOf = i => subType[i.key] ?? i.subType;
  const perText = u => { const c = cons[u.key] || {}, d = Berne.defaults(u.line, c.unit), per = c.per || d.per; return (per || Object.values(c.colors || {}).some(v => v && v.per)) ? `${per || "by color"} ${d.unit}${Object.keys(c.colors || {}).length ? " (+ by color)" : ""}${u.kind === "chart" ? " (length by size)" : u.kind === "sized" || u.kind === "cut" ? ` (${u.line.measure.replace(/^.*?\s(?=\d+\s*@)/, "")})` : ""}` : "to enter"; };
  function editor(item, map, def, label, list) {
    const e = el("input", { type: "text", value: map[item.key] ?? def });
    e.setAttribute("aria-label", `${label} ${item.code}`); if (list) e.setAttribute("list", list);
    e.onchange = () => { map[item.key] = e.value.trim(); store.set(); stale(); };
    return e;
  }
  function showItems() {
    const base = items.filter(i => !tickedOnly || selected.has(i.key));
    const all = el("input", { type: "checkbox", title: "Select all shown" }); all.setAttribute("aria-label", "Select all shown");
    const col = (label, get, extra) => ({ key: label, label, w: WIDTH[label] || 100, vals: i => one(get(i)), cell: get, ...extra });
    const cols = [
      { key: "tick", label: "", w: 40, head: all, vals: () => [""], cell: i => { const b = el("input", { type: "checkbox", checked: selected.has(i.key) }); b.setAttribute("aria-label", `Select ${i.code}`); b.onchange = () => { b.checked ? selected.add(i.key) : selected.delete(i.key); stale(); tickedOnly ? showItems() : count(rows); }; return b; } },
      col("Item code", i => i.code), col("Legacy Part #", i => i.legacy), col("Item name", i => i.name), col("Type", i => i.type, { w: 130 }),
      col("Sub type", subOf, { w: 130, cell: i => editor(i, subType, i.subType, "Sub type", "bnsubs") }),
      col("Location", i => i.locations.join(" | "), { vals: i => i.locations, cell: i => clamp(i.locations.join(" | ")) }),
      col("Styles", i => i.styles.join(", "), { vals: i => i.styles }),
      col("Consumption / garment", i => i.uses.map(u => `${u.style.code}: ${perText(u)}`).join("\n"), { w: 200, vals: i => i.uses.map(perText), cell: i => el("div", null, ...i.uses.map(u => el("div", { textContent: `${u.style.code}: ${perText(u)}` }))) }),
      col("Supplier", supOf, { w: 140, cell: i => editor(i, supplier, i.supplier, "Supplier") })];
    const rows = sorted(base.filter(i => passes(i, cols, itemState)), cols, itemState);
    all.onchange = () => { rows.forEach(i => all.checked ? selected.add(i.key) : selected.delete(i.key)); stale(); showItems(); };
    grid($("bng1"), cols, rows, itemState, key => base.filter(i => passes(i, cols, itemState, key)), showItems);
    count(rows);
  }
  function count(rows) {
    $("bnn").textContent = `${selected.size} of ${items.length} items ticked` + (rows.length < items.length ? ` · ${rows.length} shown` : "");
    $("bnticked").textContent = tickedOnly ? "Show all items" : "Show ticked only";
    const box = $("bng1").querySelector('th input'); if (box) box.checked = !!rows.length && rows.every(i => selected.has(i.key));
    $("bnnext").disabled = !selected.size; root.querySelector('[data-step="2"]').disabled = !selected.size;
    if (!result) root.querySelector('[data-step="3"]').disabled = true;
  }

  /* zipper lengths by size: tech pack length, with the actual length typed where it differs or is missing */
  function lengthsDialog(r, zs, text) {
    closePop();
    const ov = () => (r.c.lengths = r.c.lengths || {});
    const rows = zs.rows.map(z => {
      const e = el("input", { type: "text", value: (r.c.lengths || {})[z.key] || "", placeholder: z.tech ? "same as tech pack" : "type length" });
      e.setAttribute("aria-label", `Length ${z.label}`);
      e.onchange = () => { if (e.value.trim()) ov()[z.key] = e.value.trim(); else delete ov()[z.key]; if (!Object.keys(ov()).length) delete r.c.lengths; paint(); };
      const st = el("td"), paint = () => {
        const v = Berne.parseLen(e.value), bad = e.value.trim() && v === null;
        e.className = bad || (!z.tech && v === null && Berne.parseLen(r.c.length) === null) ? "nt" : "";
        st.textContent = bad ? "not a length" : v !== null ? (z.tech && Math.abs(z.tech.value - v) < 1e-9 ? "same as tech pack" : "changed") : z.tech ? "tech pack" : Berne.parseLen(r.c.length) !== null ? "single length" : "MISSING";
      };
      paint();
      return { z, e, tr: el("tr", null, el("td", { textContent: z.label }), el("td", { textContent: String(z.qty) }), el("td", { textContent: z.tech ? z.tech.text : "not found" }), el("td", null, e), st) };
    });
    const all = el("input", { type: "text", placeholder: "length for all sizes" });
    const fill = el("button", { type: "button", textContent: "Fill all", onclick: () => { if (!all.value.trim()) return; rows.forEach(x => { x.e.value = all.value.trim(); x.e.onchange(); }); } });
    const reset = el("button", { type: "button", textContent: "Back to tech pack", onclick: () => rows.forEach(x => { x.e.value = ""; x.e.onchange(); }) });
    const box = el("div", { className: "pop lenpop", role: "dialog" },
      el("h3", { textContent: `Zipper length by size - ${r.u.style.code} ${r.i.code}` }),
      el("p", { textContent: `${r.u.line.locations} (${text}). Type the actual length only where it is missing or differs from the tech pack; waist x inseam sizes share one length per waist when the tech pack does.` }),
      el("div", { className: "lenfill" }, all, fill, reset),
      el("table", null, el("thead", null, el("tr", null, ...["Size", "Garments", "Tech pack", "Actual length", ""].map(t => el("th", { textContent: t })))), el("tbody", null, ...rows.map(x => x.tr))),
      el("div", { className: "lenfill" }, el("button", { type: "button", textContent: "Done", onclick: () => { closePop(); store.set(); stale(); showCons(); } })));
    Object.assign(box.style, { position: 'fixed', left: '50%', top: '8vh', transform: 'translateX(-50%)', maxHeight: '80vh', overflow: 'auto', width: 'min(640px,94vw)', background: 'var(--bg,#fff)', color: 'inherit', border: '1px solid #999', borderRadius: '8px', padding: '14px', boxShadow: '0 8px 30px rgba(0,0,0,.3)', zIndex: 50 });
    document.body.appendChild(box); pop = box;
  }

  const usedMine = (u, matched) => (matched || []).filter(p => Berne.isUsed(u, [p]));
  const colorSet = r => r.i.uses.reduce((n, u) => n + Object.values((cons[u.key] || {}).colors || {}).filter(v => v && (v.per || v.waste || v.supplier)).length, 0);
  /* Fabric consumption, style wise and color wise. One block per style that uses the item: consumption / wastage for
     the whole style, then each item color of that style (own consumption, wastage, supplier where it differs).
     The totals at the bottom are what will be booked: required quantity per item color and supplier. */
  function colorsDialog(r, matched) {
    closePop();
    const has = v => v !== undefined && v !== "" && v !== null && !isNaN(+v);
    const baseSup = supplier[r.i.key] ?? r.i.supplier ?? "", gw = () => $("bnw").value || "0", blocks = [];
    for (const u of [r.u]) {            // only the style / BOM line of the row that was clicked
      const crs = Berne.colorRows(u.style, u.line, usedMine(u, matched), true);
      if (crs.length) blocks.push({ u, crs, c: cons[u.key] = cons[u.key] || {}, d: Berne.defaults(u.line, (cons[u.key] || {}).unit) });
    }
    blocks.sort((a, b) => a.u.style.code.localeCompare(b.u.style.code) || a.u.line.no - b.u.line.no);
    const unit = blocks.length ? blocks[0].d.unit : "", fmt = n => (Math.round(n * 100) / 100).toLocaleString();
    const sumBody = el("tbody"), calc = [];
    const refresh = () => {
      const tot = new Map();
      for (const f of calc) {
        const x = f(); if (!x) continue;
        const k = x.color + "|" + x.sup, t = tot.get(k) || { color: x.color, sup: x.sup, qty: 0, req: 0 };
        t.qty += x.qty; t.req += x.req; tot.set(k, t);
      }
      sumBody.replaceChildren(...[...tot.values()].sort((a, b) => a.color.localeCompare(b.color) || a.sup.localeCompare(b.sup)).map(t =>
        el("tr", null, el("td", { textContent: t.color }), el("td", { textContent: t.sup || "-" }), el("td", { textContent: fmt(t.qty) }), el("td", { textContent: `${fmt(t.req)} ${unit}` }))));
    };
    const field = (obj, key, type, ph, after) => { const e = el("input", { type, value: obj()[key] ?? "", placeholder: ph }); if (type === "number") { e.min = "0"; e.step = "any"; }
      e.onchange = () => { after(e.value.trim()); refresh(); }; return e; };
    const body = [];
    for (const b of blocks) {
      const sp = field(() => b.c, "per", "number", "type", v => { if (v) b.c.per = v; else delete b.c.per; paintAll(); });
      const sw = field(() => b.c, "waste", "number", gw(), v => { if (v) b.c.waste = v; else delete b.c.waste; paintAll(); });
      const paints = [], paintAll = () => paints.forEach(f => f());
      body.push(el("tr", { className: "grp" }, el("td", { colSpan: 3, textContent: `${b.u.style.code} - ${b.u.style.name} (BOM line ${b.u.line.no})` }),
        el("td", null, sp), el("td", null, sw), el("td", { colSpan: 2, textContent: "value for all colors" })));
      for (const cr of b.crs) {
        const cur = () => (b.c.colors || {})[cr.key] || {}, ov = () => (b.c.colors = b.c.colors || {});
        const set = (f, v) => { if (v) (ov()[cr.key] = ov()[cr.key] || {})[f] = v; else if (ov()[cr.key]) delete ov()[cr.key][f]; const o = ov()[cr.key]; if (o && !o.per && !o.waste && !o.supplier) delete ov()[cr.key]; if (!Object.keys(ov()).length) delete b.c.colors; };
        const per = field(cur, "per", "number", "style value", v => { set("per", v); paint(); });
        const waste = field(cur, "waste", "number", "style value", v => { set("waste", v); paint(); });
        const sup = field(cur, "supplier", "text", baseSup || "supplier", v => set("supplier", v)); sup.setAttribute("list", "bnsups");
        const need = el("td"), st = el("td");
        const eff = () => ({ per: has(cur().per) ? +cur().per : has(b.c.per) ? +b.c.per : b.d.per || 0, waste: has(cur().waste) ? +cur().waste : has(b.c.waste) ? +b.c.waste : +gw() });
        const paint = () => { const e = eff(); per.className = cr.notOnPo || e.per > 0 ? "" : "nt";
          need.textContent = cr.notOnPo ? "" : e.per > 0 ? fmt(cr.qty * e.per * (1 + e.waste / 100)) : "";
          st.textContent = cr.notOnPo ? "not on this PO" : e.per > 0 ? (has(cur().per) ? "color value" : "style value") : "MISSING"; };
        paints.push(paint); paint();
        calc.push(() => { if (cr.notOnPo) return null; const e = eff(); return e.per > 0 ? { color: cr.color + (cr.ref ? ` (${cr.ref})` : ""), sup: String(cur().supplier || "").trim() || baseSup, qty: cr.qty, req: cr.qty * e.per * (1 + e.waste / 100) } : null; });
        body.push(el("tr", null, el("td", { textContent: cr.color + (cr.ref ? ` (${cr.ref})` : "") }), el("td", { textContent: [...cr.garments].join(", ") }), el("td", { textContent: cr.qty ? String(cr.qty) : "-" }),
          el("td", null, per), el("td", null, waste), el("td", null, sup), el("td", { className: "num" }, need), st));
        // required cell shows number; keep status in last column
        body[body.length - 1].replaceChildren(...[...body[body.length - 1].children].slice(0, 6), need, st);
      }
    }
    refresh();
    const dl = el("datalist", { id: "bnsups" }, ...[...new Set(items.map(i => supplier[i.key] ?? i.supplier).filter(Boolean))].map(v => el("option", { value: v })));
    const box = el("div", { className: "pop lenpop", role: "dialog" }, dl,
      el("h3", { textContent: `${r.u.style.code} - ${r.i.code} by color (BOM line ${r.u.line.no})` }),
      el("p", { textContent: `${r.i.name}. Style ${r.u.style.code} only. Type the consumption (${unit} per garment) and wastage for each item color of this style, and the supplier where it differs (different mill / cuttable width). Empty color boxes use the style value on the first line. The total for the whole PO is worked out when the booking is created.` }),
      el("table", null, el("thead", null, el("tr", null, ...["Style / item color", "Garment colors", "Garments", `Consumption (${unit})`, "Wastage %", "Supplier", `Required (${unit})`, ""].map(t => el("th", { textContent: t })))), el("tbody", null, ...body)),
      el("h4", { textContent: `Required for ${r.u.style.code} (this style only)` }),
      el("table", null, el("thead", null, el("tr", null, ...["Item color", "Supplier", "Garments", "Required"].map(t => el("th", { textContent: t })))), sumBody),
      el("div", { className: "lenfill" }, el("button", { type: "button", textContent: "Done", onclick: () => { closePop(); store.set(); stale(); showCons(); } })));
    Object.assign(box.style, { position: 'fixed', left: '50%', top: '6vh', transform: 'translateX(-50%)', maxHeight: '86vh', overflow: 'auto', width: 'min(1060px,97vw)', background: 'var(--bg,#fff)', color: 'inherit', border: '1px solid #999', borderRadius: '8px', padding: '14px', boxShadow: '0 8px 30px rgba(0,0,0,.3)', zIndex: 50 });
    box.querySelectorAll("table").forEach(t => { t.style.width = "100%"; t.style.fontSize = "13px"; });
    box.querySelectorAll("tr.grp td").forEach(td => td.style.cssText += ";background:rgba(120,140,170,.18);font-weight:600");
    document.body.appendChild(box); pop = box;
  }

  /* ---- 2. consumption ---- */
  function showCons() {
    const matched = pos.length ? Berne.matchOrders(styles, pos).matched : null;
    // only the BOM lines the uploaded PO colorways really use
    const base = items.filter(i => selected.has(i.key)).flatMap(i => i.uses.filter(u => !matched || Berne.isUsed(u, matched)).map(u => {
      const c = cons[u.key] = cons[u.key] || {}, d = Berne.defaults(u.line, c.unit);
      return { i, u, c, d };
    }));
    const per = r => r.c.per ?? r.d.per ?? "";
    const col = (label, w, get, extra) => ({ key: label, label, w, vals: r => one(get(r)), cell: get, ...extra });
    const cols = [
      col("Item code", 80, r => r.i.code), col("Legacy Part #", 92, r => r.i.legacy), col("Item name", 320, r => r.i.name), col("Style", 84, r => r.u.style.code), col("BOM line", 78, r => r.u.line.no),
      col("Location", 420, r => r.u.line.locations, { cell: r => clamp(r.u.line.locations) }),
      col("Tech pack measure", 190, r => r.u.line.measure.replace(/^NA\s*/, ""), { cell: r => {
        const text = r.u.line.measure.replace(/^NA\s*/, "");
        if (!["chart", "sized"].includes(r.u.kind)) return text;
        const mine = (matched || []).filter(p => Berne.isUsed(r.u, [p]));
        if (!mine.length) return text;
        const zs = Berne.zipSizes(r.u.style, r.u.line, mine), lens = () => r.c.lengths || {};
        const miss = zs.rows.filter(z => !z.tech && Berne.parseLen(lens()[z.key]) === null && Berne.parseLen(r.c.length) === null).length;
        const edited = Object.keys(lens()).length;
        const b = el("button", { type: "button", className: "ghost", textContent: miss ? `Lengths: ${miss} missing` : edited ? `Lengths: ${edited} changed` : "Lengths by size" });
        if (miss) b.classList.add("nt");
        b.onclick = () => lengthsDialog(r, zs, text);
        return el("div", null, el("div", { textContent: text + (zs.rows.some(z => !z.tech) ? " (not in chart)" : "") }), b);
      } }),
      col("Per garment", 115, per, { vals: r => one(per(r) === "" ? "(Missing)" : per(r)), cell: r => {
        const e = el("input", { type: "number", min: "0", step: "any", value: per(r) });
        const covered = () => { const crs = Berne.colorRows(r.u.style, r.u.line, usedMine(r.u, matched)); return crs.length && crs.every(c => ((r.c.colors || {})[c.key] || {}).per); };
        const paint = () => e.className = e.value || covered() ? "" : "nt";
        e.onchange = () => { if (e.value === "" || +e.value === Berne.defaults(r.u.line, r.c.unit).per) delete r.c.per; else r.c.per = e.value; paint(); store.set(); stale(); };
        paint(); e.setAttribute("aria-label", `Consumption ${r.u.style.code} ${r.i.code}`); return e;
      } }),
      col("By color", 110, r => r.u.kind === "input" ? (colorSet(r) ? `${colorSet(r)} set` : "-") : "", { cell: r => {
        if (r.u.kind !== "input") return "";
        const b = el("button", { type: "button", className: "ghost", textContent: colorSet(r) ? `By color: ${colorSet(r)} set` : "By color" });
        b.onclick = () => colorsDialog(r, matched); return b;
      } }),
      col("Unit", 90, r => r.d.unit, { cell: r => {
        const units = r.u.kind === "cut" ? ["Mtr", "Yd"] : r.u.kind === "input" ? (/thread/i.test(r.u.line.product) ? ["Mtr", "Yd", "Cone"] : ["Yd", "Mtr", "Kg"]) : [r.d.unit];
        const s = el("select", null, ...units.map(x => el("option", { textContent: x, selected: x === r.d.unit })));
        s.onchange = () => { r.c.unit = s.value; delete r.c.per; store.set(); stale(); showCons(); };
        return s;
      } }),
      col("Wastage %", 105, r => r.c.waste ?? "", { cell: r => {
        const e = el("input", { type: "number", min: "0", step: "any", value: r.c.waste ?? "", placeholder: $("bnw").value });
        e.onchange = () => { if (e.value === "") delete r.c.waste; else r.c.waste = e.value; store.set(); stale(); };
        return e;
      } })];
    const rows = sorted(base.filter(r => passes(r, cols, consState)), cols, consState);
    grid($("bng2"), cols, rows, consState, key => base.filter(r => passes(r, cols, consState, key)), showCons);
  }
  $("bnw").onchange = () => { stale(); showCons(); };
  ["bnrp", "bnrl"].forEach(id => $(id).onchange = stale);

  /* ---- 3. booking ---- */
  const options = () => ({ roundPcs: +$("bnrp").value || 1, roundLen: +$("bnrl").value || 1 });
  $("bncr").onclick = () => {
    $("bncm").textContent = "";
    if (!pos.length) { $("bncm").textContent = "Load a PO first."; return; }
    result = Berne.createBooking(styles, pos, { keys: items.filter(i => selected.has(i.key)).map(i => i.key), cons, supplier, subType, waste: +$("bnw").value || 0 });
    result.warns = [...new Set([...loadWarns, ...itemWarns, ...result.warns])];
    showWarns(result.warns); reset(bookState); go(3);
  };
  const NUM = ["GMT qty", "Consumption", "Wastage %", "Required", "Book qty"];
  const LIST = { "Styles": "Style", "Garment colors": "Garment color", "Garment sizes": "Garment size", "PO No": "PO No", "Location": "Location" };
  // columns of the current view. In the combined view a filter on an attribute works on the underlying rows, so quantities are recalculated.
  function bookingView() {
    const detail = $("bnview").value === "detail", labels = detail ? Berne.DETAIL_COLS : Berne.COLS;
    const attr = new Set(Berne.DETAIL_COLS.filter(c => !["GMT qty", "Required", "Remarks"].includes(c)));
    const cols = labels.map(label => {
      const field = detail ? label : LIST[label] || (attr.has(label) ? label : null);     // null = calculated column
      return { key: field || label, field, label, w: WIDTH[label] || 100,
        vals: r => field && r._rows ? [...new Set(r._rows.map(x => String(x[field])))] : one(r[field || label]),
        cell: r => label === "Location" || label === "Garment sizes" ? clamp(r[label]) : NUM.includes(label) ? fmtCell(r[label]) : r[label],
        cls: r => (NUM.includes(label) ? "n" : "") + (label === "Remarks" && r[label] ? "nt" : "") };
    });
    const base = result.rows;
    // filters that belong to the other view stay stored but are applied on the underlying rows
    const rowFilters = Object.keys(bookState.f).filter(k => attr.has(k));
    const passRow = (r, skip) => rowFilters.every(k => k === skip || bookState.f[k].has(String(r[k])));
    const build = skip => {
      const d = base.filter(r => passRow(r, skip));
      if (detail) return d.filter(r => passes(r, cols.filter(c => !attr.has(c.key)), bookState, skip));
      return Berne.combine(d, options()).filter(r => passes(r, cols.filter(c => !c.field), bookState, skip));
    };
    return { detail, cols, build };
  }
  const fmtCell = v => typeof v === "number" ? v.toLocaleString("en-US", { maximumFractionDigits: 6 }) : v;
  let shownRows = [];
  function showBooking() {
    if (!result) return;
    const V = bookingView(), rows = sorted(V.build(), V.cols, bookState);
    shownRows = V.detail ? rows : rows.flatMap(r => r._rows);
    grid($("bng3"), V.cols, rows, bookState, V.build, showBooking);
    const booked = V.detail ? Berne.combine(shownRows, options()) : rows, totals = {};
    booked.forEach(r => totals[r.Unit] = (totals[r.Unit] || 0) + r["Book qty"]);
    $("bng").value = fmt(Berne.garmentQty(shownRows));
    $("bnci").replaceChildren(el("span", { textContent: rows.length ? `${new Set(shownRows.map(r => r._item)).size} items · ${rows.length} rows${isFiltered(bookState) ? " (filtered / sorted)" : ""}` : result.rows.length ? "Nothing matches the filters" : "Nothing to book - see the notes" }),
      ...Object.entries(totals).map(([u, q]) => el("span", null, "Book qty ", el("b", { textContent: `${fmt(q)} ${u}` }))));
    $("bnx").disabled = !rows.length;
  }
  $("bnview").onchange = showBooking;
  $("bnpr").onclick = () => window.print();
  const filterText = () => Object.entries(bookState.f).map(([k, v]) => `${k} = ${[...v].slice(0, 5).join(" / ")}${v.size > 5 ? " ..." : ""}`).join("; ");
  $("bnx").onclick = () => {
    const rows = shownRows, used = new Set(rows.map(r => r["PO No"])), codes = [...new Set(rows.map(r => r["Item code"]))];
    const keep = new Set(rows), ordered = result.rows.filter(r => keep.has(r));
    const bytes = Berne.writeXlsx(Berne.bookingSheets(ordered, styles, pos.filter(p => used.has(p.po)), result.warns, options(), new Date().toLocaleDateString("en-GB"), filterText()));
    const a = el("a", { href: URL.createObjectURL(new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" })), download: `Berne_booking_PO${[...used].join("-")}_${codes.length === 1 ? codes[0] : codes.length + "items"}${filterText() ? "_filtered" : ""}.xlsx`.replace(/[^\w.\- ]/g, "") });
    document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  };

  // shared with the Check booking screen (check-ui.js)
  /* drag and drop: drop files on a file box (also anywhere on the page edge of the box); files are added to the ones already chosen */
  function dropZone(input) {
    const box = input.closest("label") || input.parentElement, ok = (input.accept || "").toLowerCase().split(",").map(t => t.trim()).filter(Boolean);
    const hint = el("span", { className: "mu", textContent: "or drag and drop here", style: "display:block;font-weight:400;font-size:11px;margin-top:2px" });
    Object.assign(box.style, { border: "1.5px dashed #9aa3ad", borderRadius: "8px", padding: "8px 10px", transition: "background .12s,border-color .12s" });
    box.append(hint);
    const on = v => { box.style.background = v ? "rgba(80,140,255,.14)" : ""; box.style.borderColor = v ? "#3b82f6" : "#9aa3ad"; };
    const add = files => {
      const dt = new DataTransfer(), seen = new Set(), skipped = [];
      for (const f of [...input.files, ...files]) {
        const ext = "." + f.name.split(".").pop().toLowerCase();
        if (ok.length && !ok.includes(ext)) { skipped.push(f.name); continue; }
        const k = f.name + "|" + f.size + "|" + f.lastModified; if (seen.has(k)) continue; seen.add(k); dt.items.add(f);
      }
      input.files = dt.files; input.dispatchEvent(new Event("change", { bubbles: true }));
      hint.textContent = skipped.length ? `Not accepted here: ${skipped.join(", ")} (needs ${ok.join(" / ")})` : "or drag and drop here";
      hint.style.color = skipped.length ? "#c0392b" : "";
    };
    let depth = 0;
    box.addEventListener("dragenter", e => { e.preventDefault(); depth++; on(true); });
    box.addEventListener("dragover", e => { e.preventDefault(); if (e.dataTransfer) e.dataTransfer.dropEffect = "copy"; });
    box.addEventListener("dragleave", () => { if (--depth <= 0) { depth = 0; on(false); } });
    box.addEventListener("drop", e => { e.preventDefault(); e.stopPropagation(); depth = 0; on(false); if (e.dataTransfer && e.dataTransfer.files.length) add([...e.dataTransfer.files]); });
  }
  // a file dropped beside the boxes must not make the browser open it
  for (const t of ["dragover", "drop"]) window.addEventListener(t, e => { if (e.dataTransfer && [...e.dataTransfer.types || []].includes("Files")) e.preventDefault(); });
  root.querySelectorAll('input[type="file"]').forEach(dropZone);

  window.BerneUI = { dropZone, el, grid, passes, sorted, closePop, clamp, withPdfLib, data: () => ({ styles, pos }) };

  // the Berne tables need more width than the Montbell page
  new MutationObserver(() => document.querySelector("main").classList.toggle("bnwide", !root.hidden)).observe(root, { attributes: true, attributeFilter: ["hidden"] });
})();
