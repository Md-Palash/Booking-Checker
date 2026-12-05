/* Buyer selector */
(function(){const s=document.getElementById("buyer"),show=b=>{s.value=b;document.getElementById("buyer-montbell").hidden=b!="montbell";document.getElementById("buyer-berne").hidden=b!="berne";document.getElementById("bt").textContent=b=="berne"?"Berne":"Montbell 27SS"};
s.onchange=()=>{show(s.value);history.replaceState(null,"","#"+s.value)};show(location.hash=="#berne"?"berne":"montbell")})();
