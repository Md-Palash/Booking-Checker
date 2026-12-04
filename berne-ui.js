/* Berne booking screen. All element ids start with "bn" so nothing clashes with the Montbell page. */
(function () {
  const root = document.getElementById("buyer-berne");
  const $ = id => document.getElementById(id);
  const el = (tag, props, ...kids) => { const e = Object.assign(document.createElement(tag), props || {}); kids.forEach(k => k != null && e.append(k)); return e; };
  const fmt = n => (Math.round(n * 100) / 100).toLocaleString("en-US");

  root.innerHTML = `
  <div class="tabs noprint" style="margin-bottom:12px"><button class="on">Create booking</button><button disabled title="Next module">Check booking (coming next)</button></div>
  <div class="card noprint"><div class="grid">
    <div><label for="bnft">Tech packs (PDF) - you can select several</label><input type="file" id="bnft" accept=".pdf" multiple></div>
    <div><label for="bnfp">Purchase orders (Excel) - you can select several</label><input type="file" id="bnfp" accept=".xls,.xlsx" multiple></div></div>
    <p style="margin:12px 0 0"><button class="p" id="bnload">Load files</button><span id="bnmsg" class="mu" role="status"></span></p>
    <div id="bnfiles" class="wrap" style="margin-top:8px"></div></div>
  <div class="card noprint bnwarn" id="bnwn" hidden><details open><summary><b id="bnwt"></b></summary><ul id="bnwl"></ul></details></div>
  <div class="card noprint" id="bnic" hidden>
    <label for="bnq">1. Tick the item(s) to book</label>
    <div class="bnf" id="bnif"></div>
    <div class="mu" id="bnn"></div>
    <div class="wrap" style="max-height:420px;margin-top:8px"><table id="bnit"></table></div>
    <datalist id="bnsubs"></datalist>
    <div class="mu" style="margin-top:6px">"Keep size wise": tick it only if the item differs by garment size or colorway even when item color and size are the same (for example printed size or barcode labels).</div></div>
  <div class="card noprint" id="bncc" hidden>
    <label>2. Check consumption per garment</label>
    <div class="mu">Values come from the tech pack. Yellow boxes are not in the tech pack (fabric, thread): type them in, or that line is not booked.</div>
    <label style="display:inline-block;margin-top:6px;font-weight:normal"><input type="checkbox" id="bnmiss"> Show only lines still missing consumption</label>
    <div class="wrap" style="max-height:320px;margin-top:8px"><table id="bnct"></table></div>
    <p style="margin:10px 0 0">Wastage % <input type="number" id="bnw" value="0" min="0" step="any"> &nbsp;Pieces round up to <input type="number" id="bnrp" value="1" min="1"> &nbsp;
    Metre / yard round up to <input type="number" id="bnrl" value="1" min="0.01" step="any"> &nbsp;
    <button class="p" id="bncr">Create booking</button> <span id="bncm" class="bad" role="status"></span></p></div>
  <div class="card" id="bnco" hidden>
    <div style="display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap;margin-bottom:10px">
      <div><div id="bnci"></div><div class="noprint" style="margin-top:6px"><button id="bnx">Download Excel</button> <button id="bnpr">Print</button>
        <select id="bnview" aria-label="View"><option value="booking">Booking (combined)</option><option value="detail">Breakdown (style, color, garment size)</option></select></div></div>
      <div class="tot"><div><label>Garment qty</label><input id="bng" readonly></div><div><label>Booking qty</label><input id="bnb" readonly></div></div></div>
    <div class="bnf noprint" id="bnrf"></div>
    <div class="wrap" id="bnout"></div></div>`;

  let styles = [], pos = [], items = [], itemWarns = [], loadWarns = [], result = null;
  const itemFilter = {}, resultFilter = {};
  let resultSearch = "";
  const selected = new Set();
  const store = { get() { try { return JSON.parse(localStorage.getItem("berne.booking.v1")) || {}; } catch (e) { return {}; } }, set() { try { localStorage.setItem("berne.booking.v1", JSON.stringify({ cons, supplier, subType, split })); } catch (e) { /* storage blocked: values stay for this visit */ } } };
  const saved = store.get(), cons = saved.cons || {}, supplier = saved.supplier || {}, subType = saved.subType || {}, split = saved.split || {};

  function showWarns(list) {
    $("bnwn").hidden = !list.length;
    $("bnwt").textContent = `Check these (${list.length})`;
    $("bnwl").replaceChildren(...list.map(w => el("li", { textContent: w })));
  }
  function table(target, head, rows) {
    target.replaceChildren(el("tr", null, ...head.map(h => typeof h === "string" ? el("th", { textContent: h }) : el("th", null, h))), ...rows);
  }
  const td = (v, cls) => el("td", { className: cls || "" }, typeof v === "object" && v ? v : String(v == null ? "" : v));

  /* ---- load ---- */
  // pdf.js version used for Berne tech packs; the Montbell page keeps its own copy, so its globals are restored afterwards
  const PDFJS = "https://cdn.jsdelivr.net/npm/pdfjs-dist@6.2.108/legacy/build/";
  let libPromise = null;
  async function withPdfLib(work) {
    const keepLib = globalThis.pdfjsLib, keepWorker = globalThis.pdfjsWorker;
    delete globalThis.pdfjsWorker;
    try {
      libPromise = libPromise || import(PDFJS + "pdf.min.mjs").then(m => { m.GlobalWorkerOptions.workerSrc = PDFJS + "pdf.worker.min.mjs"; return m; });
      return await work(await libPromise);
    } catch (e) { if (/dynamically imported module|Failed to fetch/i.test(e.message)) { libPromise = null; throw new Error("PDF reader could not be downloaded. Check the internet connection."); } throw e; }
    finally { globalThis.pdfjsLib = keepLib; if (keepWorker) globalThis.pdfjsWorker = keepWorker; else delete globalThis.pdfjsWorker; }
  }

  $("bnload").onclick = async () => {
    const tf = [...$("bnft").files], pf = [...$("bnfp").files];
    if (!tf.length) { $("bnmsg").textContent = " Choose at least one tech pack."; return; }
    $("bnload").disabled = true; $("bnic").hidden = $("bncc").hidden = $("bnco").hidden = true; result = null;
    styles = []; pos = []; loadWarns = []; selected.clear(); Object.keys(itemFilter).forEach(k => delete itemFilter[k]);
    for (const f of tf) {
      $("bnmsg").textContent = ` Reading ${f.name}...`;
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
      $("bnmsg").textContent = ` Reading ${f.name}...`;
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
    const rows = [
      ...styles.map(s => el("tr", null, td("Tech pack"), td(`${s.code} ${s.name}`), td(`BOM lines ${s.bom.length} of ${s.bomTotal || "?"}`), td(`Spec issued ${s.issued}`))),
      ...pos.map(p => el("tr", null, td("PO"), td(`${p.po} ${p.vendor}`), td(`${p.lines.length} lines, ${fmt(p.total)} pcs${p.printed === p.total ? " (agrees with printed total)" : ""}`), td(`${fmt(M.matched.filter(m => m.po === p.po).reduce((a, m) => a + m.qty, 0))} pcs have a tech pack`)))];
    const t = el("table"); if (rows.length) table(t, ["Type", "File content", "Lines", "Info"], rows); $("bnfiles").replaceChildren(t);
    $("bnmsg").textContent = ` ${styles.length} tech pack(s), ${pos.length} PO(s), ${items.length} unique items.${pos.length ? "" : " Add a PO to create a booking."}`;
    $("bnic").hidden = !items.length; buildItemFilters(); showItems(); $("bnload").disabled = false;
  };

  /* ---- item list ---- */
  const supOf = i => supplier[i.key] ?? i.supplier, subOf = i => subType[i.key] ?? i.subType;
  const ITEM_FILTERS = [["Type", i => [i.type]], ["Sub type", i => [subOf(i)]], ["Style", i => i.styles], ["Supplier", i => [supOf(i)]], ["Selection", i => [selected.has(i.key) ? "Ticked" : "Not ticked"]]];
  const passes = (i, skip) => ITEM_FILTERS.every(([n, get]) => n === skip || !itemFilter[n] || get(i).includes(itemFilter[n])) &&
    `${i.code} ${i.legacy} ${i.name} ${i.type} ${subOf(i)} ${i.locations.join(" ")} ${supOf(i)} ${i.styles.join(" ")}`.toLowerCase().includes((itemFilter.q || "").toLowerCase());
  const visible = () => items.filter(i => passes(i));
  // a filter bar: search box, one drop-down per field, clear button. Drop-down choices follow the other filters.
  function filterBar(target, names, state, search, optionsFor, changed) {
    const box = el("input", { type: "text", placeholder: "Search any word", value: search.get() });
    box.setAttribute("aria-label", "Search");
    box.oninput = () => { search.set(box.value); fill(); changed(); };
    const selects = names.map(n => {
      const s = el("select"); s.setAttribute("aria-label", `Filter ${n}`);
      s.onchange = () => { state[n] = s.value; fill(); changed(); };
      return [n, s];
    });
    function fill() {
      for (const [n, s] of selects) {
        const opts = [...new Set(optionsFor(n).map(String).filter(Boolean))].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
        if (state[n] && !opts.includes(state[n])) opts.unshift(state[n]);
        s.replaceChildren(el("option", { value: "", textContent: "All" }), ...opts.map(o => el("option", { value: o, textContent: o.length > 60 ? o.slice(0, 60) + "..." : o })));
        s.value = state[n] || ""; s.className = state[n] ? "on" : "";
      }
    }
    const clear = el("button", { textContent: "Clear filters" });
    clear.onclick = () => { Object.keys(state).forEach(k => delete state[k]); search.set(""); box.value = ""; fill(); changed(); };
    target.replaceChildren(el("label", null, "Search", box), ...selects.map(([n, s]) => el("label", null, n, s)), clear);
    fill(); return fill;
  }
  let refillItems = () => {};
  function buildItemFilters() {
    refillItems = filterBar($("bnif"), ITEM_FILTERS.map(f => f[0]), itemFilter, { get: () => itemFilter.q || "", set: v => itemFilter.q = v },
      n => items.filter(i => passes(i, n)).flatMap(ITEM_FILTERS.find(f => f[0] === n)[1]), showItems);
    $("bnsubs").replaceChildren(...[...new Set(items.map(subOf).filter(Boolean))].sort().map(v => el("option", { value: v })));
  }
  function usageText(i) {
    return i.styles.map(code => `${code}: ` + i.uses.filter(u => u.style.code === code).map(u => {
      const c = cons[u.key] || {}, d = Berne.defaults(u.line, c.unit), per = c.per || d.per;
      return per ? `${per} ${d.unit}${u.kind === "chart" ? " (length by size)" : u.kind === "sized" || u.kind === "cut" ? ` (${u.line.measure.replace(/^.*?\s(?=\d+\s*@)/, "")})` : ""}` : "to enter";
    }).join(" + ")).join(" | ");
  }
  function showItems() {
    const v = visible();
    const all = el("input", { type: "checkbox", title: "Select all shown", checked: !!v.length && v.every(i => selected.has(i.key)) });
    all.setAttribute("aria-label", "Select all shown");
    all.onchange = () => { v.forEach(i => all.checked ? selected.add(i.key) : selected.delete(i.key)); showItems(); showCons(); };
    table($("bnit"), [all, "Item code", "Legacy Part #", "Item name", "Type", "Sub type", "Location", "Styles", "Consumption per garment", "Supplier", "Keep size wise"], v.map(i => {
      const box = el("input", { type: "checkbox", checked: selected.has(i.key) });
      box.setAttribute("aria-label", `Select ${i.code}`);
      box.onchange = () => { box.checked ? selected.add(i.key) : selected.delete(i.key); all.checked = v.every(x => selected.has(x.key)); count(); refillItems(); if (itemFilter.Selection) showItems(); showCons(); };
      const edit = (map, field, def, label, extra) => {
        const e = el("input", { type: "text", value: map[i.key] ?? def, placeholder: label });
        e.style.width = "120px"; e.setAttribute("aria-label", `${label} ${i.code}`); if (extra) e.setAttribute("list", extra);
        e.onchange = () => { map[i.key] = e.value.trim(); store.set(); refillItems(); stale(); };
        return e;
      };
      const keep = el("input", { type: "checkbox", checked: !!split[i.key] });
      keep.setAttribute("aria-label", `Keep size wise ${i.code}`);
      keep.onchange = () => { if (keep.checked) split[i.key] = true; else delete split[i.key]; store.set(); stale(); };
      const loc = el("div", { className: "bnloc", textContent: i.locations.join(" | "), title: i.locations.join("\n") });
      return el("tr", null, td(box), td(i.code), td(i.legacy), td(i.name, "w"), td(i.type), td(edit(subType, "subType", i.subType, "Sub type", "bnsubs")), td(loc, "w"), td(i.styles.join(", ")), td(usageText(i), "w"), td(edit(supplier, "supplier", i.supplier, "Supplier")), td(keep));
    }));
    count();
  }
  const count = () => $("bnn").textContent = `${selected.size} of ${items.length} item(s) selected, ${visible().length} shown`;
  const stale = () => { result = null; $("bnco").hidden = true; };

  /* ---- consumption ---- */
  function showCons() {
    stale(); $("bncc").hidden = !selected.size; $("bncm").textContent = ""; $("bnmiss").checked = false; if (!selected.size) return;
    const rows = [], matched = pos.length ? Berne.matchOrders(styles, pos).matched : null;
    for (const i of items.filter(i => selected.has(i.key))) for (const u of i.uses) {
      const c = cons[u.key] = cons[u.key] || {}, d = Berne.defaults(u.line, c.unit);
      const per = el("input", { type: "number", min: "0", step: "any", value: c.per ?? d.per ?? "" });
      const needed = !matched || Berne.isUsed(u, matched);
      const paint = () => per.className = per.value || (matched && !Berne.isUsed(u, matched)) ? "" : "nt";
      per.onchange = () => { if (per.value === "" || +per.value === Berne.defaults(u.line, c.unit).per) delete c.per; else c.per = per.value; paint(); store.set(); stale(); showItems(); };
      paint(); per.setAttribute("aria-label", `Consumption ${u.style.code} ${u.line.code}`);
      const units = u.kind === "cut" ? ["Mtr", "Yd"] : u.kind === "input" ? (/thread/i.test(u.line.product) ? ["Mtr", "Yd", "Cone"] : ["Yd", "Mtr", "Kg"]) : [d.unit];
      const unit = el("select", null, ...units.map(x => el("option", { textContent: x, selected: x === d.unit })));
      unit.onchange = () => { c.unit = unit.value; delete c.per; store.set(); showCons(); showItems(); };
      const w = el("input", { type: "number", min: "0", step: "any", value: c.waste ?? "", placeholder: "default" });
      w.onchange = () => { if (w.value === "") delete c.waste; else c.waste = w.value; store.set(); stale(); };
      const tr = el("tr", null, td(i.code), td(i.legacy), td(i.name, "w"), td(u.style.code), td(u.line.no), td(u.line.locations, "w"), td(u.line.measure === "NA" ? "" : u.line.measure.replace(/^NA\s*/, "")), td(per), td(unit), td(w), td(!matched ? "" : Berne.isUsed(u, matched) ? "Yes" : "No - not in PO colorways", "w"));
      tr.dataset.missing = needed && !per.value ? "1" : ""; rows.push(tr);
    }
    table($("bnct"), ["Item code", "Legacy Part #", "Item name", "Style", "BOM line", "Location", "Tech pack measure", "Per garment", "Unit", "Wastage %", "Needed for this PO"], rows);
  }
  ["bnw", "bnrp", "bnrl"].forEach(id => $(id).onchange = stale);
  $("bnmiss").onchange = () => [...$("bnct").querySelectorAll("tr[data-missing]")].forEach(tr => tr.hidden = $("bnmiss").checked && !tr.dataset.missing);

  /* ---- booking ---- */
  const options = () => ({ roundPcs: +$("bnrp").value || 1, roundLen: +$("bnrl").value || 1, split });
  $("bncr").onclick = () => {
    $("bncm").textContent = "";
    if (!pos.length) { $("bncm").textContent = "Load a PO first: booking quantity comes from the PO."; return; }
    result = Berne.createBooking(styles, pos, { keys: items.filter(i => selected.has(i.key)).map(i => i.key), cons, supplier, subType, waste: +$("bnw").value || 0 });
    result.warns = [...new Set([...loadWarns, ...itemWarns, ...result.warns])];
    showWarns(result.warns);
    Object.keys(resultFilter).forEach(k => delete resultFilter[k]); resultSearch = "";
    filterBar($("bnrf"), Berne.FILTERS, resultFilter, { get: () => resultSearch, set: v => resultSearch = v },
      n => Berne.filterRows(result.rows, { ...resultFilter, [n]: "" }, resultSearch).map(r => r[n]), showBooking);
    $("bnco").hidden = false; showBooking();
  };
  const filtered = () => Berne.filterRows(result.rows, resultFilter, resultSearch);
  const filterText = () => [...Object.entries(resultFilter).filter(e => e[1]).map(([k, v]) => `${k} = ${v}`), resultSearch ? `search "${resultSearch}"` : ""].filter(Boolean).join("; ");
  const NUM = ["GMT qty", "Consumption", "Wastage %", "Required", "Book qty"], WIDE = ["Item name", "Location", "Remarks", "Garment sizes", "Consumption / GMT"];
  function showBooking() {
    const rows = filtered(), booked = Berne.combine(rows, options()), detail = $("bnview").value === "detail", cols = detail ? Berne.DETAIL_COLS : Berne.COLS;
    const t = el("table");
    const cell = (r, c) => td(c === "Location" || c === "Garment sizes" ? el("div", { className: "bnloc", textContent: r[c], title: r[c] }) : r[c], (NUM.includes(c) ? "n " : "") + (WIDE.includes(c) ? "w " : "") + (c === "Remarks" && r[c] ? "nt" : ""));
    if (rows.length) table(t, cols, (detail ? rows : booked).map(r => el("tr", null, ...cols.map(c => cell(r, c)))));
    $("bnout").replaceChildren(t);
    const units = [...new Set(booked.map(r => r.Unit))];
    $("bng").value = fmt(Berne.garmentQty(rows));
    $("bnb").value = units.length === 1 ? `${fmt(booked.reduce((a, r) => a + r["Book qty"], 0))} ${units[0]}` : units.length ? "mixed units" : "0";
    $("bnci").textContent = rows.length ? `${new Set(rows.map(r => r._item)).size} item(s), ${booked.length} booking row(s)${filterText() ? " (filtered)" : ""}` : result.rows.length ? "Nothing matches these filters." : "Nothing to book. See the notes above.";
    $("bnx").disabled = !rows.length;
  }
  $("bnview").onchange = () => result && showBooking();
  $("bnpr").onclick = () => window.print();
  $("bnx").onclick = () => {
    const rows = filtered(), used = new Set(rows.map(r => r["PO No"])), codes = [...new Set(rows.map(r => r["Item code"]))];
    const bytes = Berne.writeXlsx(Berne.bookingSheets(rows, styles, pos.filter(p => used.has(p.po)), result.warns, options(), new Date().toLocaleDateString("en-GB"), filterText()));
    const a = el("a", { href: URL.createObjectURL(new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" })), download: `Berne_booking_PO${[...used].join("-")}_${codes.length === 1 ? codes[0] : codes.length + "items"}${filterText() ? "_filtered" : ""}.xlsx`.replace(/[^\w.\- ]/g, "") });
    document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  };
})();
