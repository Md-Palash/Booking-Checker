/* Berne "Check booking" screen. Element ids start with "bk". Uses the table and PDF reader of berne-ui.js. */
(function () {
  const root = document.getElementById("buyer-berne"), U = window.BerneUI, el = U.el;
  const $ = id => document.getElementById(id);
  const make = el("div", { id: "bkcreate" }); make.append(...root.childNodes);
  const tabs = el("div", { className: "tabs noprint bkmode" }, el("button", { id: "bkt1", textContent: "Create booking", className: "on" }), el("button", { id: "bkt2", textContent: "Check booking" }));
  const page = el("div", { id: "bkcheck", hidden: true });
  page.innerHTML = `
  <div class="card noprint">
    <div class="bkfiles">
      <label>Tech packs (PDF)<input type="file" id="bkft" accept=".pdf" multiple></label>
      <label>Purchase orders (Excel)<input type="file" id="bkfp" accept=".xls,.xlsx" multiple></label>
      <label>ERP bookings (Excel)<input type="file" id="bkfb" accept=".xls,.xlsx" multiple></label>
      <label>Consumption files (ERP booking consumption reports, one per style - or the template; optional for pieces)<input type="file" id="bkfc" accept=".xls,.xlsx" multiple></label>
    </div>
    <div class="bnbar">
      <label>Allowed extra, pieces %<input type="number" id="bkp" value="6" min="0" step="any"></label>
      <label>Metre / yard / cone %<input type="number" id="bkl" value="6" min="0" step="any"></label>
      <label>Cartons %<input type="number" id="bkc" value="8" min="0" step="any"></label>
      <button class="p" id="bkgo">Check booking</button>
      <button id="bktpl">Consumption template</button>
      <span id="bkmsg" class="mu" role="status"></span>
    </div>
  </div>
  <details class="card noprint bnnotes" id="bkwn" hidden><summary id="bkwt"></summary><ul id="bkwl"></ul></details>
  <div id="bkres" hidden>
    <div class="card">
      <div id="bkbanner" class="bkbanner" role="status"></div>
      <div class="wrap"><table id="bksum"></table></div>
    </div>
    <div class="card">
      <div class="bnbar">
        <label class="noprint">Booking<select id="bksel"></select></label>
        <label class="noprint">Rows<select id="bkview"><option value="problems">Problems only</option><option value="all">All rows</option></select></label>
        <button class="noprint" id="bkclear">Clear filters</button><button class="noprint" id="bkprint">Print</button><button class="p noprint" id="bkx">Download report</button>
        <b id="bkn" class="end"></b>
      </div>
      <ul id="bkfn" class="bkfn"></ul>
      <div class="wrap bngrid" id="bkg"></div>
    </div>
  </div>`;
  root.append(tabs, make, page);
  page.querySelectorAll('input[type="file"]').forEach(U.dropZone);
  const mode = n => { make.hidden = n !== 1; page.hidden = n !== 2; $("bkt1").className = n === 1 ? "on" : ""; $("bkt2").className = n === 2 ? "on" : ""; U.closePop(); };
  $("bkt1").onclick = () => mode(1); $("bkt2").onclick = () => mode(2);

  let data = null, result = null, shown = [], cache = {};
  const state = { f: {}, sort: null };
  const options = () => ({ maxPcs: +$("bkp").value || 0, maxLen: +$("bkl").value || 0, maxPack: +$("bkc").value || 0 });
  const cls = s => ({ "DEFECT": "bkbad", "NOT READY": "bkbad", "CHECK": "bkwarn", "CONFIRM FIRST": "bkwarn", "NOT VERIFIED": "bknv", "OK": "bkok", "READY": "bkok" })[s] || "";

  async function sheets(file) {
    const bytes = new Uint8Array(await file.arrayBuffer());
    if (bytes[0] === 0x50 && bytes[1] === 0x4B) { try { return await BerneCheck.readXlsx(bytes); } catch (e) { if (!window.XLSX) throw e; } }
    if (!window.XLSX) throw new Error("old .xls files need the online Excel library - check the internet connection, or save as .xlsx");
    const wb = XLSX.read(bytes, { type: "array" });
    return wb.SheetNames.map(n => ({ name: n, rows: XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: "", raw: false }) }));
  }
  const sig = list => list.map(f => `${f.name}:${f.size}:${f.lastModified}`).join("|");

  // tech packs and PO: from this screen, or the ones already loaded on the Create screen
  async function load(warns) {
    const tf = [...$("bkft").files], pf = [...$("bkfp").files], other = U.data();
    const say = t => $("bkmsg").textContent = t;
    let styles = other.styles, pos = other.pos, packWarns = [];
    if (tf.length) {
      if (cache.tf !== sig(tf)) {
        const list = [], w = [];
        for (const f of tf) {
          say(`Reading ${f.name}...`);
          try {
            const st = await U.withPdfLib(async lib => Berne.parse(await Berne.readPdf(lib, new Uint8Array(await f.arrayBuffer())), f.name));
            if (!st.bom.length) throw new Error("no BOM lines found");
            const old = list.findIndex(s => s.code === st.code);
            if (old < 0) list.push(st);
            else { if ((Date.parse(st.issued) || 0) > (Date.parse(list[old].issued) || 0)) list[old] = st; w.push(`${st.code} uploaded twice: the newest spec is used.`); }
          } catch (e) { w.push(`${f.name}: NOT loaded - ${e.message}`); }
        }
        list.forEach(s => s.warnings.forEach(t => w.push(`${s.code}: ${t}`)));
        cache = { ...cache, tf: sig(tf), styles: list, packWarns: w };
      }
      styles = cache.styles; packWarns = cache.packWarns;
    }
    if (pf.length) {
      pos = [];
      for (const f of pf) {
        say(`Reading ${f.name}...`);
        try { const po = Berne.parsePo(await sheets(f), f.name); if (!pos.some(p => p.po === po.po)) pos.push(po); }
        catch (e) { packWarns = [...packWarns, `${f.name}: NOT loaded - ${e.message}`]; }
      }
    }
    if (!styles.length) throw new Error("Choose the tech packs.");
    if (!pos.length) throw new Error("Choose the purchase order.");
    warns.push(...packWarns, ...pos.flatMap(p => p.warnings));
    return { styles, pos };
  }

  async function run() {
    const bf = [...$("bkfb").files];
    if (!bf.length) { $("bkmsg").textContent = "Choose at least one ERP booking file."; return; }
    $("bkgo").disabled = $("bktpl").disabled = true; $("bkres").hidden = true; result = null; U.closePop();
    try {
      const warns = [], base = await load(warns), bookings = [], cons = { rows: [], warnings: [], lengths: new Map() }, failed = [];
      for (const f of bf) {
        $("bkmsg").textContent = `Reading ${f.name}...`;
        try { bookings.push(BerneCheck.parseBooking(await sheets(f), f.name)); } catch (e) { failed.push(`${f.name}: booking NOT checked - ${e.message}`); }
      }
      for (const f of $("bkfc").files) {
        try { const c = BerneCheck.parseConsumption(await sheets(f), f.name); cons.rows.push(...c.rows); cons.warnings.push(...c.warnings); c.lengths.forEach((v, k) => cons.lengths.set(k, v)); } catch (e) { failed.push(`${f.name}: consumption file NOT read - ${e.message}`); }
      }
      if (!bookings.length) throw new Error(failed.join(" "));
      data = { ...base, bookings, cons, warns, failed };
      state.f = {}; state.sort = null; $("bksel").value = "";
      compute(); $("bkmsg").textContent = "";
    } catch (e) { $("bkmsg").textContent = e.message; }
    $("bkgo").disabled = $("bktpl").disabled = false;
  }

  function compute() {
    result = BerneCheck.check(data.styles, data.pos, data.bookings, data.cons, options());
    result.notes = [...data.failed, ...data.warns, ...result.notes];
    $("bkwn").hidden = !result.notes.length; $("bkwn").open = data.failed.length > 0;
    $("bkwt").textContent = `${result.notes.length} note(s) on the uploaded files`;
    $("bkwl").replaceChildren(...result.notes.map(t => el("li", { textContent: t })));
    const ready = result.files.filter(o => o.verdict === "READY").length, bad = result.files.filter(o => o.verdict === "NOT READY").length;
    const all = ready === result.files.length && !data.failed.length;
    $("bkbanner").className = "bkbanner " + (all ? "bkok" : bad || data.failed.length ? "bkbad" : "bkwarn");
    $("bkbanner").textContent = (all ? "READY to share with the supplier" : `${ready} of ${result.files.length} booking(s) ready to share · ${bad} not ready · ${result.files.length - ready - bad} to confirm first`) + (data.failed.length ? ` · ${data.failed.length} file(s) not read` : "");
    const head = ["Booking", "Supplier", "Verdict", "Defects", "To confirm", "Not verified", "OK"];
    $("bksum").replaceChildren(el("tr", null, ...head.map(t => el("th", { textContent: t }))), ...result.files.map((o, i) => {
      const link = el("button", { className: "bklink", textContent: o.bk.ref, title: o.bk.file, onclick: () => { $("bksel").value = String(i); state.f = {}; show(); $("bkg").scrollIntoView({ block: "nearest" }); } });
      return el("tr", null, el("td", null, link), el("td", { textContent: o.bk.supplier }), el("td", { textContent: o.verdict, className: cls(o.verdict) }),
        ...["defect", "check", "unverified", "ok"].map(k => el("td", { className: "n", textContent: o.counts[k] })));
    }));
    const keep = $("bksel").value;
    $("bksel").replaceChildren(el("option", { value: "", textContent: "All bookings" }), ...result.files.map((o, i) => el("option", { value: String(i), textContent: o.bk.ref })));
    $("bksel").value = keep;
    $("bkres").hidden = false; show();
  }

  const WIDTH = { "Status": 108, "Booking": 210, "SL": 52, "Style": 96, "Garment color": 112, "Item code": 84, "Item name": 190, "Item color": 100, "Item size": 100, "Booked": 82, "Required": 90, "Unit": 60, "Difference": 98, "Difference %": 100, "Booked GMT qty": 112, "PO GMT qty": 96, "Consumption / GMT": 140, "Findings": 360, "Checked against": 220, "Excel row": 90 };
  const NUM = ["Booked", "Required", "Difference", "Difference %", "Booked GMT qty", "PO GMT qty"];
  const columns = () => BerneCheck.COLS.map(label => ({
    key: label, label, w: WIDTH[label] || 100, vals: r => [String(r[label] ?? "")],
    cell: r => ["Findings", "Checked against"].includes(label) ? U.clamp(String(r[label])) : typeof r[label] === "number" ? r[label].toLocaleString("en-US") : r[label],
    cls: r => label === "Status" ? cls(r.Status) : NUM.includes(label) ? "n" : ""
  }));
  // most important columns first on screen
  const ORDER = ["Status", "SL", "Style", "Item code", "Item name", "Item color", "Item size", "Booked", "Required", "Unit", "Difference %", "Findings", "Difference", "Garment color", "Booked GMT qty", "PO GMT qty", "Consumption / GMT", "Checked against", "Booking", "Excel row"];
  function show() {
    if (!result) return;
    const pick = $("bksel").value, files = pick === "" ? result.files : [result.files[+pick]];
    const cols = columns().sort((a, b) => ORDER.indexOf(a.key) - ORDER.indexOf(b.key));
    const base = files.flatMap(o => o.rows).filter(r => $("bkview").value === "all" || r.Status !== "OK");
    const build = skip => base.filter(r => U.passes(r, cols, state, skip));
    shown = U.sorted(build(), cols, state);
    U.grid($("bkg"), cols, shown, state, build, show);
    $("bkn").textContent = shown.length ? `${shown.length} row(s)` : base.length ? "Nothing matches the filters" : "No problems found";
    $("bkfn").replaceChildren(...files.flatMap(o => o.notes.map(n => el("li", null, el("span", { className: "bktag " + cls(n.sev), textContent: n.sev }), ` ${o.bk.ref}: ${n.text}`))));
  }

  const download = (bytes, name) => {
    const a = el("a", { href: URL.createObjectURL(new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" })), download: name });
    document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  };
  const today = () => new Date().toLocaleDateString("en-GB");
  $("bkgo").onclick = run;
  $("bksel").onchange = () => { state.f = {}; show(); }; $("bkview").onchange = show;
  $("bkclear").onclick = () => { state.f = {}; state.sort = null; show(); };
  $("bkprint").onclick = () => window.print();
  ["bkp", "bkl", "bkc"].forEach(i => $(i).onchange = () => result && compute());
  $("bkx").onclick = () => {
    const pick = $("bksel").value, res = pick === "" ? result : { ...result, files: [result.files[+pick]] };
    const name = pick === "" ? `Berne_booking_check_${result.files.length}_files` : `Check_${res.files[0].bk.ref}_${res.files[0].verdict}`;
    download(Berne.writeXlsx(BerneCheck.reportSheets(res, res.files.flatMap(o => o.rows), today())), name.replace(/[^\w.\- ]/g, "_") + ".xlsx");
  };
  $("bktpl").onclick = async () => {
    $("bktpl").disabled = true;
    try {
      const base = data && !$("bkft").files.length ? data : await load([]);
      download(Berne.writeXlsx(BerneCheck.templateSheets(base.styles, base.pos, result)), "Berne_consumption_template.xlsx");
      $("bkmsg").textContent = "Fill in the Consumption column, then upload it as the consumption file.";
    } catch (e) { $("bkmsg").textContent = e.message; }
    $("bktpl").disabled = false;
  };
})();
