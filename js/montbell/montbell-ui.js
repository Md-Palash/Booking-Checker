/* Montbell screen: create and check booking */
const $=id=>document.getElementById(id),esc=s=>String(s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const V="https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/",PO={cMapUrl:V+"cmaps/",cMapPacked:true,standardFontDataUrl:V+"standard_fonts/"};
pdfjsLib.GlobalWorkerOptions.workerSrc="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
let D=null,mode=1,CR=null,CRB="1",CK=null;
const tbl=(cols,rows,cls)=>`<table><tr>${cols.map(c=>`<th>${c}</th>`).join("")}</tr>${rows.map(r=>`<tr>${cols.map(c=>`<td class="${cls&&cls(c,r)||""}">${esc(r[c]==null?"":r[c])}</td>`).join("")}</tr>`).join("")}</table>`;
const numc=c=>["GMT qty","GMT per order","Booked","Required","Min","Max","Book qty"].includes(c)?"n":"";
const fmt=n=>(Math.round(n*100)/100).toLocaleString();
function setMode(n){mode=n;$("m1").className=n==1?"on":"";$("m2").className=n==2?"on":"";$("dk").hidden=n==1;$("cv").hidden=n!=1;$("kv").hidden=n!=2;$("msg").textContent="";$("go").textContent=n==1?"Load files":"Load files and check"}
$("m1").onclick=()=>setMode(1);$("m2").onclick=()=>setMode(2);
const bytes=async f=>new Uint8Array(await f.arrayBuffer());
function warn(list){$("wn").hidden=!list.length;if(!list.length)return;$("wt").textContent=`Data warnings (${list.length}) - items listed here may be missing or wrong in the results`;
$("wl").innerHTML=list.slice(0,60).map(x=>`<li>${esc(x)}</li>`).join("")+(list.length>60?`<li>... and ${list.length-60} more</li>`:"")}
$("go").onclick=async()=>{const fb=$("fb").files[0],fo=$("fo").files[0],fk=$("fk").files[0];
if(!fb||!fo||(mode==2&&!fk)){$("msg").textContent=" Please choose all required files.";return}
$("go").disabled=true;$("msg").textContent=" Reading files...";$("cc").hidden=$("co").hidden=$("kc").hidden=$("ko").hidden=true;warn([]);
try{const all=Montbell.parseBom(await Montbell.readPdf(pdfjsLib,await bytes(fb),PO)),cl=Montbell.cleanBom(all),bom=cl.bom;
if(!bom.length)throw new Error("No BOM lines found. Check that this is the Montbell BOM PDF and that you are online (PDF fonts load from the internet).");
const wb=XLSX.read(await fo.arrayBuffer()),od=Montbell.readOrder(wb.SheetNames.map(n=>({name:n,rows:XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,defval:""})})));
if(!od.rows)throw new Error("No order rows found (need Style, Color, Size and 1st Qty values)");
D={bom,od,bk:null};warn([...cl.warns,...Montbell.audit(bom,od)]);
const info=`Read ${bom.length} FACTORY BOM lines (${new Set(bom.map(i=>i.style)).size} styles) and ${od.rows} order rows (sheet "${od.sheet}")`;
if(mode==2){D.bk=Montbell.parseBooking(await Montbell.readPdf(pdfjsLib,await bytes(fk),PO));if(!D.bk.groups.length)throw new Error("No booking lines found - the PDF layout may differ from the sample");$("kc").hidden=false;runCheck();$("msg").textContent=` ${info} and ${D.bk.groups.length} booking lines.`}
else{fillItems();$("cc").hidden=false;$("msg").textContent=` ${info}. Tick the item(s) to book.`}}
catch(e){$("msg").textContent=" Error: "+e.message}$("go").disabled=false};
/* ---- create ---- */
function fillItems(){const dm=Montbell.descMap(D.bom),g={};for(const i of D.bom)(g[i.code]=g[i.code]||new Set()).add(i.style);D.sel=new Set();D.items=Object.keys(g).sort().map(c=>({c,d:dm[c],n:g[c].size}));showItems()}
const vis=()=>{const q=$("sq").value.toLowerCase();return D.items.filter(x=>(x.c+" "+x.d).toLowerCase().includes(q))};
function showItems(){const v=vis();$("itb").innerHTML=`<tr><th style="width:36px"><input type="checkbox" id="ia" title="Select all shown"${v.length&&v.every(x=>D.sel.has(x.c))?" checked":""}></th><th>Item code</th><th>Description</th><th>Styles</th></tr>`+
v.map(x=>`<tr><td><input type="checkbox" class="ik" value="${esc(x.c)}"${D.sel.has(x.c)?" checked":""}></td><td>${esc(x.c)}</td><td>${esc(x.d)}</td><td class="n">${x.n}</td></tr>`).join("");cnt()}
const cnt=()=>$("sn").textContent=D.sel.size+" item(s) selected";
$("sq").oninput=()=>D&&showItems();
$("itb").onchange=e=>{const t=e.target;if(t.id=="ia"){vis().forEach(x=>t.checked?D.sel.add(x.c):D.sel.delete(x.c));showItems()}else if(t.classList.contains("ik")){t.checked?D.sel.add(t.value):D.sel.delete(t.value);cnt();$("ia").checked=vis().every(x=>D.sel.has(x.c))}};
const CC=["Style","Color","Item name","Item code","Description","Item color","Size","Unit","GMT qty","Required","Book qty"];
$("cr").onclick=()=>{const codes=[...D.sel].sort();if(!codes.length){$("msg").textContent=" Tick at least one item first.";return}
$("msg").textContent="";CRB=$("qb").value;const P={r:+$("rr").value||5,ry:+$("ry").value||1};
CR=[].concat(...codes.map(c=>Montbell.createBooking(D.bom,D.od,c,CRB,P)));$("co").hidden=false;
const sts=[...new Set(CR.map(r=>r.Style))].sort();$("sf").innerHTML=`<option value="">All styles</option>`+sts.map(s=>`<option>${esc(s)}</option>`).join("");
$("ci").textContent=CR.length?`${codes.length} item(s), ${CR.length} booking rows, ${sts.length} style(s)`:"No order quantity found for the selected item(s) - nothing to book.";showCreate()};
const cview=()=>{const s=$("sf").value;return s?CR.filter(r=>r.Style==s):CR};
function showCreate(){const rows=cview(),units=[...new Set(rows.map(r=>r.Unit))];
$("ct").innerHTML=rows.length?tbl(CC,rows,numc):"";
$("sg").value=rows.length?fmt(Montbell.garmentQty(D.od,CRB,rows)):"0";$("sb").value=fmt(rows.reduce((a,r)=>a+r["Book qty"],0));
$("su").textContent=units.length>1?"(booking qty adds different units: "+units.join(", ")+")":units[0]||""}
$("sf").onchange=()=>CR&&showCreate();
$("cx").onclick=()=>{if(!CR||!CR.length)return;const rows=cview(),wb=XLSX.utils.book_new(),s=$("sf").value;
XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows.map(r=>Object.fromEntries(CC.map(c=>[c,r[c]])))),"Booking");
XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet([{Style:s||"All",Basis:$("qb").selectedOptions[0].text,"Garment qty":$("sg").value,"Booking qty":$("sb").value,Items:[...new Set(rows.map(r=>r["Item code"]))].join(", ")}]),"Summary");
const codes=new Set(CR.map(r=>r["Item code"]));XLSX.writeFile(wb,`booking_${codes.size==1?[...codes][0]:"multi_items"}_${s||"all_styles"}.xlsx`)};
$("cp").onclick=()=>window.print();
/* ---- check ---- */
const KC=["Style","Color","Item name","Description","Item color","Size","GMT qty","GMT per order","Booked","Required","Min","Max","Status","Issues"];
function runCheck(){if(!D||!D.bk)return;const P={r:+$("pr").value||5,ry:1,s:(+$("ps").value||0)/100,t:+$("pt").value||0};
CK=Montbell.checkBooking(D.bom,D.od,D.bk,P);const p=CK.filter(r=>r.Status=="PASS").length,f=CK.length-p;
const lines=new Set(CK.filter(r=>r.Status=="FAIL").map(r=>r.Style+r.Color+r["Item name"])).size;
const tot=D.bk.groups.reduce((a,g)=>a+g.rows.reduce((b,r)=>b+r.book,0),0);
$("ko").hidden=false;$("chips").innerHTML=`<span>Rows checked: <b>${CK.length}</b></span><span class="ok">PASS: ${p}</span><span class="${f?"bad":"ok"}">FAIL: ${f}</span><span class="mu">Booking lines with a failing row: ${lines} / ${D.bk.groups.length}</span><span>Rows with notes: ${CK.filter(r=>r.Issues.includes("Note:")).length}</span>`;
$("meta").innerHTML=esc(`PO ${D.bk.head.po} | Book no ${D.bk.head.book} | Printed total ${D.bk.head.total} vs rows ${fmt(tot)} ${Math.abs(tot-+D.bk.head.total)<1e-6?"(agree)":"(DIFFER - a row may be missing or misread)"}`)+`<br>Columns detected from the PDF headers: <b>${esc((D.bk.head.columns||[]).join(" | "))}</b>`+(D.bk.head.hasFg?"":"<br>This booking has no garment-color column: lines are matched to the BOM by style + item color (color shown as BOM garment colors, joined with +).");
const rows=$("flt").value=="fail"?CK.filter(r=>r.Status=="FAIL"):CK;
$("kt").innerHTML=tbl(KC,rows,(c,r)=>(r._bad.includes(c)||(c=="Status"&&r.Status=="FAIL")?"mm ":r._note.includes(c)?"nt ":c=="Status"?"ok ":"")+(c=="Issues"||c=="Description"||c=="Item name"?"w ":"")+numc(c))}
["pr","ps","pt","flt"].forEach(i=>$(i).onchange=runCheck);
$("kx").onclick=async()=>{if(!CK)return;const wb=Montbell.buildCheckWorkbook(ExcelJS,CK,KC),buf=await wb.xlsx.writeBuffer(),a=document.createElement("a");
a.href=URL.createObjectURL(new Blob([buf],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}));a.download="booking_check_report.xlsx";a.click()};
setMode(1);
