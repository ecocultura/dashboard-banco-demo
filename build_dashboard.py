#!/usr/bin/env python3
"""Lee el Excel y genera dashboard.html (autocontenido, funciona sin internet).
Uso:  python build_dashboard.py [archivo.xlsx] [salida.html]
Requiere: pip install openpyxl  (solo para generar; el HTML no necesita nada)"""
TEMPLATE = r'''<!DOCTYPE html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Banco Andino · Panel de análisis</title>
<style>
:root{--bg:#eef1f4;--card:#fff;--ink:#14202b;--mut:#66727f;--line:#dde3e9;--pri:#0f6b5c;--p2:#c98a1b;--p3:#2f5d9e;--p4:#b4465a;--p5:#7a5aa6;--p6:#7f8c8d}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,-apple-system,Roboto,Arial,sans-serif;display:flex;min-height:100vh}
nav{width:216px;flex:none;background:#fff;border-right:1px solid var(--line);padding:20px 12px;position:sticky;top:0;height:100vh;overflow:auto}
nav h1{font:700 19px Georgia,serif;margin:0 8px 2px;color:var(--pri)}nav p{margin:0 8px 18px;color:var(--mut);font-size:12px}
nav button{display:block;width:100%;text-align:left;border:0;background:none;padding:9px 10px;border-radius:6px;font:inherit;color:var(--ink);cursor:pointer;margin-bottom:2px}
nav button:hover{background:#f1f5f4}nav button.on{background:var(--pri);color:#fff}button:focus-visible,select:focus-visible,input:focus-visible{outline:2px solid var(--p3);outline-offset:1px}
main{flex:1;min-width:0;padding:22px 26px 40px}
header{display:flex;justify-content:space-between;align-items:flex-end;gap:16px;flex-wrap:wrap;margin-bottom:16px}
header h2{margin:0;font:700 26px Georgia,serif}header span{color:var(--mut);font-size:13px}
select,input{font:inherit;padding:7px 10px;border:1px solid var(--line);border-radius:6px;background:#fff;color:var(--ink)}
.kp{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;margin-bottom:16px}
.k{background:var(--card);border:1px solid var(--line);border-left:4px solid var(--pri);border-radius:6px;padding:12px 14px}
.k small{color:var(--mut);display:block}.k b{font:700 24px Georgia,serif;display:block;margin:2px 0}.k em{font-style:normal;font-size:12px;color:var(--mut)}
.g{display:grid;grid-template-columns:repeat(auto-fit,minmax(340px,1fr));gap:14px}.w2{grid-column:span 2}
@media(max-width:820px){body{flex-direction:column}nav{width:100%;height:auto;position:static;display:flex;flex-wrap:wrap;gap:4px}nav h1,nav p{display:none}nav button{width:auto}.w2{grid-column:auto}}
.card{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:14px 16px}.card h3{margin:0 0 4px;font-size:15px}.card .h{color:var(--mut);font-size:12px;margin:0 0 10px}
.b{display:grid;grid-template-columns:minmax(80px,38%) 1fr auto;gap:8px;align-items:center;margin:5px 0;font-size:13px}.bl{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.bt{background:#edf1f0;height:10px;border-radius:5px;overflow:hidden}.bt i{display:block;height:100%;background:var(--pri)}.b b{font-variant-numeric:tabular-nums}
.dn{display:flex;gap:16px;align-items:center;flex-wrap:wrap}.ring{width:120px;height:120px;border-radius:50%;position:relative;flex:none}.ring:after{content:"";position:absolute;inset:26px;background:#fff;border-radius:50%}
.dn ul{list-style:none;margin:0;padding:0;flex:1;min-width:140px}.dn li{margin:3px 0}.dn i,.lg i{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:6px}.dn small{color:var(--mut)}
svg{width:100%;height:auto}.gr{stroke:#e5eaee}.ax{font-size:10px;fill:var(--mut)}.lg{display:flex;gap:14px;font-size:12px;color:var(--mut)}
.tw{overflow:auto;max-height:420px}table{border-collapse:collapse;width:100%;font-size:13px}th{position:sticky;top:0;background:#f6f8fa;text-align:left;padding:7px 8px;border-bottom:1px solid var(--line);white-space:nowrap}td{padding:6px 8px;border-bottom:1px solid #eef1f4;white-space:nowrap}
td.n,th.n{text-align:right;font-variant-numeric:tabular-nums}tr.cl{cursor:pointer}tr.cl:hover td,tr.sel td{background:#eaf3f1}
.tag{padding:1px 7px;border-radius:10px;font-size:12px;background:#eef1f4}.bad{background:#f7dfe3;color:#8a2a3b}.ok{background:#dff0ea;color:#0b5446}
footer{margin-top:22px;color:var(--mut);font-size:12px}.bar{display:flex;gap:10px;margin-bottom:10px;flex-wrap:wrap}

.seg{display:flex;gap:8px;flex-wrap:wrap;margin:4px 0 12px}.seg button,.tg{border:1px solid var(--line);background:#fff;padding:8px 16px;border-radius:20px;cursor:pointer;font:inherit;color:var(--ink)}.seg button:hover,.tg:hover{border-color:var(--pri)}.seg button.on{background:var(--pri);color:#fff;border-color:var(--pri)}
.fi{border-left:4px solid var(--pri);margin-bottom:22px}.in{margin:0 0 12px;padding-left:18px}.in li{margin:3px 0}
.sh{display:flex;justify-content:space-between;align-items:center;margin:6px 0 10px}.sh h3{margin:0;font:700 19px Georgia,serif}
.al{display:grid;grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:10px}.ac{background:#fff;border:1px solid var(--line);border-radius:8px;overflow:hidden}.ac.op{grid-column:1/-1;border-color:var(--pri)}
.ah{display:block;width:100%;text-align:left;border:0;background:none;padding:12px 14px;font:inherit;cursor:pointer;color:var(--ink)}.ah span{display:block;color:var(--mut);font-size:12px}.ac.op .ah{background:#eaf3f1}.ah:hover{background:#f1f5f4}.ah:focus-visible{outline:2px solid var(--p3);outline-offset:-2px}
.md{position:fixed;inset:0;background:rgba(20,32,43,.5);display:none;align-items:center;justify-content:center;padding:16px;z-index:9}.md.on{display:flex}
.fc{background:#fff;border-radius:10px;max-width:680px;width:100%;max-height:92vh;overflow:auto;padding:22px 24px;position:relative}.fc h4{margin:16px 0 6px;font-size:13px;color:var(--pri);border-bottom:1px solid var(--line);padding-bottom:3px}
.hd{display:flex;gap:14px;align-items:center}.hd h3{margin:0;font:700 22px Georgia,serif}.hd .h{margin:0 0 4px}.av{width:56px;height:56px;border-radius:50%;background:var(--pri);color:#fff;display:flex;align-items:center;justify-content:center;font:700 19px Georgia,serif;flex:none}
.x{position:absolute;top:8px;right:12px;border:0;background:none;font-size:26px;cursor:pointer;color:var(--mut)}.df{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:8px 14px}.df small{color:var(--mut);display:block;font-size:12px}.df b{font-weight:600}
.cm{display:grid;grid-template-columns:90px 1fr 1fr;gap:10px;align-items:center;margin:8px 0}.cm small{color:var(--mut);display:block;margin-top:2px}

.vbc{display:flex;gap:8px;height:300px;border-bottom:1px solid var(--line);margin-top:6px}.vc{flex:1;min-width:0;height:100%;display:flex;flex-direction:column;justify-content:flex-end}
.vv{text-align:center;font-size:11px;color:var(--mut);font-variant-numeric:tabular-nums;margin-bottom:3px;white-space:nowrap}
.vc button{border:0;background:var(--pri);border-radius:4px 4px 0 0;cursor:pointer;color:#fff;padding:0;display:flex;align-items:center;justify-content:center;overflow:hidden;font:inherit;font-size:12px;width:100%}
.vc button:hover{background:#0b574b}.vc button.sel{background:var(--p2)}.vc button span{writing-mode:vertical-rl;transform:rotate(180deg);white-space:nowrap}
.vl{display:flex;gap:8px;margin-top:6px}.vl span{flex:1;min-width:0;text-align:center;font-size:12px;color:var(--mut);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}

/* ====== TEMA OSCURO PROFESIONAL ====== */
:root{--bg:#070d19;--card:#0f1a2e;--card2:#0b1424;--ink:#e6edf7;--mut:#8c9bb5;--line:rgba(148,170,210,.16);--pri:#22d3ee;--p2:#fbbf24;--p3:#60a5fa;--p4:#fb7185;--p5:#a78bfa;--p6:#8c9bb5;--glow:34,211,238;color-scheme:dark}
body{background:radial-gradient(1100px 600px at 85% -10%,rgba(34,211,238,.11),transparent 60%),radial-gradient(900px 600px at 0% 105%,rgba(167,139,250,.11),transparent 60%),#070d19;background-attachment:fixed;color:var(--ink)}
*{scrollbar-width:thin;scrollbar-color:#2a3a57 transparent}
nav{background:linear-gradient(180deg,rgba(15,26,46,.95),rgba(9,16,30,.95));border-right:1px solid var(--line);box-shadow:6px 0 30px rgba(0,0,0,.35)}
nav h1{color:#e6edf7;text-shadow:0 0 18px rgba(34,211,238,.45)}nav p{color:var(--mut)}
nav button{color:var(--ink);transition:background .15s,transform .15s,box-shadow .15s}
nav button:hover{background:rgba(34,211,238,.09);transform:translateX(3px)}
nav button.on{background:linear-gradient(135deg,#0e7490,#1d4ed8);color:#fff;box-shadow:0 0 18px rgba(34,211,238,.35),inset 0 1px 0 rgba(255,255,255,.25)}
select,input{background:#0b1424;color:var(--ink);border:1px solid var(--line)}select:hover,input:hover{border-color:rgba(34,211,238,.5)}
header h2{text-shadow:0 2px 18px rgba(34,211,238,.25)}
.k{background:linear-gradient(160deg,rgba(24,38,66,.95),rgba(13,22,40,.95));border:1px solid var(--line);border-left:3px solid var(--pri);box-shadow:0 10px 26px rgba(0,0,0,.4),inset 0 1px 0 rgba(255,255,255,.07);transition:transform .18s,box-shadow .18s}
.k:hover{transform:translateY(-3px);box-shadow:0 14px 30px rgba(0,0,0,.5),0 0 22px rgba(34,211,238,.2),inset 0 1px 0 rgba(255,255,255,.1)}
.k b{color:#fff;text-shadow:0 0 14px rgba(34,211,238,.35)}
.card{background:linear-gradient(165deg,rgba(20,33,58,.92),rgba(11,19,35,.92));border:1px solid var(--line);box-shadow:0 12px 32px rgba(0,0,0,.42),inset 0 1px 0 rgba(255,255,255,.06)}
.fi{border-left:3px solid var(--pri);box-shadow:0 12px 32px rgba(0,0,0,.42),-8px 0 24px -10px rgba(34,211,238,.5),inset 0 1px 0 rgba(255,255,255,.06)}
.sh h3{color:#e6edf7}
/* barras horizontales con relieve */
.bt{background:#070e1c;height:12px;border-radius:7px;box-shadow:inset 0 2px 4px rgba(0,0,0,.7),0 1px 0 rgba(255,255,255,.06)}
.bt i{background:linear-gradient(180deg,#a5f3fc 0%,#22d3ee 35%,#0e7490 100%);border-radius:7px;box-shadow:0 0 10px rgba(34,211,238,.5),inset 0 1px 0 rgba(255,255,255,.6),inset 0 -2px 3px rgba(0,0,0,.4)}
.b{padding:2px 4px;border-radius:6px;transition:background .15s}.b:hover{background:rgba(34,211,238,.08)}.b:hover .bt i{filter:brightness(1.2);box-shadow:0 0 16px rgba(34,211,238,.8),inset 0 1px 0 rgba(255,255,255,.6)}
/* barras verticales (cilindros) */
.vbc{border-bottom:1px solid var(--line)}.vv{color:#b6c4dc}
.vc button{position:relative;overflow:visible;border-radius:3px 3px 0 0;background:linear-gradient(90deg,rgba(0,0,0,.45),rgba(255,255,255,.24) 28%,rgba(255,255,255,0) 55%,rgba(0,0,0,.45)),linear-gradient(180deg,#22d3ee,#0e7490);box-shadow:0 0 14px rgba(34,211,238,.28),0 8px 14px rgba(0,0,0,.45);transition:transform .18s,filter .18s,box-shadow .18s;font-weight:600}
.vc button:before{content:"";position:absolute;left:0;right:0;top:-6px;height:12px;border-radius:50%;background:radial-gradient(ellipse at 50% 40%,#cffafe,#67e8f9 60%,#22d3ee)}
.vc button span{position:relative;z-index:1;text-shadow:0 1px 3px rgba(0,0,0,.7)}
.vc button:hover{transform:translateY(-5px) scale(1.03);filter:brightness(1.22);box-shadow:0 0 26px rgba(34,211,238,.75),0 14px 20px rgba(0,0,0,.5)}
.vc button.sel{background:linear-gradient(90deg,rgba(0,0,0,.45),rgba(255,255,255,.24) 28%,rgba(255,255,255,0) 55%,rgba(0,0,0,.45)),linear-gradient(180deg,#fbbf24,#b45309);box-shadow:0 0 18px rgba(251,191,36,.4),0 8px 14px rgba(0,0,0,.45)}
.vc button.sel:before{background:radial-gradient(ellipse at 50% 40%,#fef3c7,#fcd34d 60%,#fbbf24)}
.vc button:focus-visible{outline:2px solid #fff;outline-offset:3px}
.vl span{color:var(--mut)}
/* donas con relieve */
.ring{transform:perspective(520px) rotateX(38deg);margin:-10px 0 10px;filter:drop-shadow(0 14px 8px rgba(0,0,0,.65)) drop-shadow(0 0 14px rgba(34,211,238,.18))}
.ring:before{content:"";position:absolute;inset:0;border-radius:50%;background:radial-gradient(circle at 30% 22%,rgba(255,255,255,.38),transparent 55%),radial-gradient(circle at 70% 85%,rgba(0,0,0,.35),transparent 55%)}
.ring:after{background:radial-gradient(circle at 50% 30%,#0f1a2e,#060b16);box-shadow:inset 0 5px 10px rgba(0,0,0,.8),0 1px 0 rgba(255,255,255,.1)}
.dn li{padding:2px 6px;border-radius:5px;transition:background .15s}.dn li:hover{background:rgba(255,255,255,.07)}
.dn i,.lg i{box-shadow:0 0 8px currentColor}
/* líneas */
.gr{stroke:rgba(255,255,255,.07)}svg polyline{stroke-linejoin:round;stroke-linecap:round;filter:drop-shadow(0 7px 5px rgba(0,0,0,.6)) drop-shadow(0 0 5px rgba(255,255,255,.18))}
/* tablas y etiquetas */
th{background:#0c1628;color:#b6c4dc;border-bottom:1px solid var(--line)}td{border-bottom:1px solid rgba(148,170,210,.09)}
tr.cl{transition:background .12s}tr.cl:hover td,tr.sel td{background:rgba(34,211,238,.1)}tr.cl:hover td:first-child{box-shadow:inset 3px 0 0 var(--pri)}
.tag{background:rgba(255,255,255,.08);color:#cdd8ea}.bad{background:rgba(251,113,133,.16);color:#fda4af}.ok{background:rgba(52,211,153,.16);color:#6ee7b7}
/* botones, acordeones */
.seg button,.tg{background:linear-gradient(180deg,#16233d,#0e182c);color:var(--ink);border:1px solid var(--line);box-shadow:0 4px 10px rgba(0,0,0,.35),inset 0 1px 0 rgba(255,255,255,.08);transition:transform .15s,box-shadow .15s,border-color .15s}
.seg button:hover,.tg:hover{border-color:rgba(34,211,238,.7);transform:translateY(-2px);box-shadow:0 8px 18px rgba(0,0,0,.45),0 0 18px rgba(34,211,238,.3)}
.seg button.on{background:linear-gradient(135deg,#0e7490,#1d4ed8);color:#fff;border-color:rgba(34,211,238,.6);box-shadow:0 0 20px rgba(34,211,238,.4),inset 0 1px 0 rgba(255,255,255,.3)}
.ac{background:linear-gradient(165deg,rgba(20,33,58,.92),rgba(11,19,35,.92));border:1px solid var(--line);box-shadow:0 6px 16px rgba(0,0,0,.35);transition:transform .16s,box-shadow .16s,border-color .16s}
.ac:hover{transform:translateY(-3px);border-color:rgba(34,211,238,.55);box-shadow:0 12px 24px rgba(0,0,0,.45),0 0 22px rgba(34,211,238,.22)}
.ac.op{border-color:rgba(34,211,238,.6);box-shadow:0 0 26px rgba(34,211,238,.2),0 12px 24px rgba(0,0,0,.45);transform:none}
.ah{color:var(--ink)}.ah:hover{background:rgba(34,211,238,.07)}.ac.op .ah{background:rgba(34,211,238,.1)}
/* fichas flotantes */
.md{background:rgba(3,7,18,.74);backdrop-filter:blur(7px) saturate(1.2);-webkit-backdrop-filter:blur(7px) saturate(1.2)}
.fc{background:linear-gradient(165deg,#15233f,#0a1222 70%);border:1px solid rgba(125,211,252,.35);border-radius:14px;color:var(--ink);
box-shadow:0 0 0 1px rgba(34,211,238,.18),0 0 28px 2px rgba(34,211,238,.32),0 0 90px 10px rgba(99,102,241,.25),0 0 160px 30px rgba(34,211,238,.10),0 40px 70px -10px rgba(0,0,0,.8),inset 0 1px 0 rgba(255,255,255,.14)}
.md.on .fc{animation:flota .38s cubic-bezier(.2,.85,.25,1)}
@keyframes flota{from{opacity:0;transform:translateY(22px) scale(.965)}to{opacity:1;transform:none}}
@media(prefers-reduced-motion:reduce){.md.on .fc{animation:none}*{transition:none!important}}
.fc h4{color:#67e8f9;border-bottom:1px solid var(--line)}.hd h3{color:#fff;text-shadow:0 0 16px rgba(34,211,238,.35)}
.av{background:linear-gradient(135deg,#0e7490,#6d28d9);box-shadow:0 0 18px rgba(99,102,241,.55),inset 0 1px 0 rgba(255,255,255,.3)}
.x{color:var(--mut);transition:color .15s,transform .15s}.x:hover{color:#fff;transform:rotate(90deg)}
.fc .cm .bt i{background:linear-gradient(180deg,#a5f3fc,#22d3ee 40%,#0e7490)}
footer{color:var(--mut)}
</style></head><body>
<nav><h1>Banco Andino</h1><p>Panel de análisis · datos ficticios</p><div id="nv"></div></nav>
<main><header><div><h2 id="tt"></h2><span id="ds"></span></div><label>Sede <select id="sd"></select></label></header><div id="c"></div>
<footer>MM = miles de millones de pesos (COP). Los datos de clientes, cuentas, créditos y transacciones son una muestra; Finanzas cubre el total de cada sede.</footer></main>
<div id=md class=md onclick="if(event.target===this)cl()"><div class=fc id=fc></div></div>
<script>
const D=__DATA__;
const P=['#22d3ee','#fbbf24','#a78bfa','#fb7185','#34d399','#60a5fa','#f472b6','#a3e635'];
const CAL='Calificación_Desempeño (1-5)',CLI='Clima_Laboral (1-5)';
const $=s=>document.querySelector(s),nf=n=>Math.round(n).toLocaleString('es-CO');
const sede={};D.Sedes.forEach(s=>sede[s.ID_Sede]=s);
const E={};D.Empleados.forEach(e=>E[e.ID_Empleado]=e);
D.Talento_Humano.forEach(t=>{const e=E[t.ID_Empleado];t.sede=e.ID_Sede;t.area=e.Área;t.estado=e.Estado});
let S='',T='resumen',PV='areas',PA='',PR=false,CV='prod',CA='',CR=false;
const CN={};D.Clientes.forEach(x=>CN[x.ID_Cliente]=x.Nombre_Cliente);
function setC(v){CV=v;draw()}function setCA(k){CA=CA===k?'':k;draw()}function togM(){CR=!CR;draw()}
function cr(id){const x=D.Creditos.find(r=>r.ID_Crédito===id),cu=D.Clientes.find(r=>r.ID_Cliente===x.ID_Cliente),P=D.Creditos.filter(r=>r.Producto===x.Producto),O=D.Creditos.filter(r=>r.ID_Cliente===x.ID_Cliente),
 days=(new Date('2026-12-03')-new Date(x.Fecha_Desembolso))/864e5,tr=Math.min(x.Plazo_Meses,Math.round(days/30.44)),d=x.Días_Mora,
 cm=(l,v,r,f)=>{const mx=Math.max(v,r,1e-9);return`<div class=cm><span>${l}</span><div><div class=bt><i style="width:${v/mx*100}%"></i></div><small>Este crédito: <b>${f(v)}</b></small></div><div><div class=bt><i style="width:${r/mx*100}%;background:#6b7fa6"></i></div><small>Promedio del producto: ${f(r)}</small></div></div>`},f=(l,v)=>`<div><small>${l}</small><b>${v}</b></div>`;
 $('#fc').innerHTML=`<button class=x onclick="cl()" aria-label=Cerrar>&times;</button><div class=hd><div class=av>CR</div><div><h3>${x.ID_Crédito}</h3><p class=h>${x.Producto} · ${cu.Nombre_Cliente}</p><span class="tag ${d>90?'bad':d>30?'':'ok'}">${x.Categoría_Riesgo}</span> <small>${d===0?'Al día':d+' días de mora'}</small></div></div>
 <h4>Condiciones</h4><div class=df>${f('Monto desembolsado',money(x.Monto_Desembolsado_COP))}${f('Plazo',x.Plazo_Meses+' meses')}${f('Tasa efectiva anual',pct(x.Tasa_EA))}${f('Cuota mensual',money(x.Cuota_Mensual_COP))}${f('Desembolso',x.Fecha_Desembolso)}${f('Garantía real',x.Con_Garantía_Real)}</div>
 <h4>Estado actual</h4><div class=df>${f('Saldo de capital',money(x.Saldo_Capital_COP))}${f('Pagado del monto',pct(1-x.Saldo_Capital_COP/x.Monto_Desembolsado_COP))}${f('Cuotas transcurridas',tr+' de '+x.Plazo_Meses)}${f('Días de mora',d)}${f('Provisión',money(x.Provisión_COP))}${f('Sede',sede[x.ID_Sede].Ciudad)}</div>
 <h4>Cliente</h4><div class=df>${f('Segmento',cu.Segmento)}${f('Score crediticio',cu.Score_Crediticio)}${f('Nivel de riesgo',cu.Nivel_Riesgo)}${f('Ingreso anual',money(cu.Ingreso_Anual_COP))}${f('Cuota / ingreso mensual',pct(x.Cuota_Mensual_COP/(cu.Ingreso_Anual_COP/12)))}${f('Créditos con el banco',O.length+' · '+money(sum(O,r=>r.Saldo_Capital_COP)))}</div>
 <h4>Comparado con su producto</h4>${cm('Tasa',x.Tasa_EA,avg(P,r=>r.Tasa_EA),pct)}${cm('Saldo',x.Saldo_Capital_COP,avg(P,r=>r.Saldo_Capital_COP),money)}${cm('Días de mora',d,avg(P,r=>r.Días_Mora),v=>v.toFixed(0))}`;$('#md').classList.add('on')}
const TH={};D.Talento_Humano.forEach(t=>TH[t.ID_Empleado]=t);
const ins=a=>'<ul class=in>'+a.map(x=>`<li>${x}</li>`).join('')+'</ul>';
function setV(v){PV=v;draw()}function setA(k){PA=PA===k?'':k;draw()}function togR(){PR=!PR;draw()}
function cl(){$('#md').classList.remove('on')}document.addEventListener('keydown',e=>e.key==='Escape'&&cl());
function emp(id){const e=E[id],t=TH[id],L=D.Empleados.filter(x=>x.Área===e.Área&&x.Estado==='Activo'),H=D.Talento_Humano.filter(x=>x.area===e.Área&&x.estado==='Activo');
 const cm=(l,v,r,f)=>{const m=Math.max(v,r,1e-9);return`<div class=cm><span>${l}</span><div><div class=bt><i style="width:${v/m*100}%"></i></div><small>Esta persona: <b>${f(v)}</b></small></div><div><div class=bt><i style="width:${r/m*100}%;background:#6b7fa6"></i></div><small>Promedio del área: ${f(r)}</small></div></div>`};
 const nv=t[CAL]>=4.5?'Sobresaliente':t[CAL]>=4?'Alto':t[CAL]>=3.5?'Adecuado':'Por mejorar',f=(l,v)=>`<div><small>${l}</small><b>${v}</b></div>`;
 $('#fc').innerHTML=`<button class=x onclick="cl()" aria-label=Cerrar>&times;</button><div class=hd><div class=av>${e.Nombre[0]}${e.Apellidos[0]}</div><div><h3>${e.Nombre} ${e.Apellidos}</h3><p class=h>${e.Cargo} · ${e.Área}</p><span class="tag ${e.Estado==='Activo'?'ok':'bad'}">${e.Estado}</span> <small>${e.ID_Empleado}</small></div></div>
 <h4>Datos del puesto</h4><div class=df>${f('Sede',sede[e.ID_Sede].Nombre_Sede)}${f('Contrato',e.Tipo_Contrato)}${f('Ingreso',e.Fecha_Ingreso)}${f('Antigüedad',e.Antigüedad_Años.toFixed(1)+' años')}${f('Salario mensual',money(e.Salario_Mensual_COP))}${f('Costo anual para el banco',money(t.Costo_Empleador_Anual_COP))}</div>
 <h4>Datos personales</h4><div class=df>${f('Edad',e.Edad+' años')}${f('Género',e.Género==='F'?'Mujer':'Hombre')}${f('Educación',e.Nivel_Educativo)}${f('Cursos certificados',t.Cursos_Certificados)}</div>
 <h4>Desempeño (${t.Año_Evaluación})</h4><div class=df>${f('Calificación',t[CAL].toFixed(1)+' · '+nv)}${f('Clima laboral',t[CLI].toFixed(1))}${f('Potencial',t.Potencial)}${f('Promociones (3 años)',t.Promociones_Últimos_3_Años)}${f('Bono',money(t.Bono_Desempeño_COP))}${f('Ausentismo',t.Días_Ausentismo+' días')}</div>
 <h4>Comparado con su área</h4>${cm('Salario',e.Salario_Mensual_COP,avg(L,x=>x.Salario_Mensual_COP),money)}${cm('Desempeño',t[CAL],avg(H,x=>x[CAL]),v=>v.toFixed(2))}${cm('Capacitación',t.Horas_Capacitación,avg(H,x=>x.Horas_Capacitación),v=>v.toFixed(0)+' h')}
 ${e.Estado!=='Activo'?`<h4>Retiro</h4><div class=df>${f('Fecha',t.Fecha_Retiro||'-')}${f('Motivo',t.Motivo_Retiro||'-')}</div>`:''}`;$('#md').classList.add('on')}
const fl=(a,k)=>S?a.filter(r=>r[k]===S):a;
const sum=(a,f)=>a.reduce((s,x)=>s+(+f(x)||0),0),avg=(a,f)=>a.length?sum(a,f)/a.length:0;
const grp=(a,k,v)=>{const m={};a.forEach(x=>{const q=typeof k==='function'?k(x):x[k];m[q]=(m[q]||0)+(v?+v(x)||0:1)});return Object.entries(m)};
const money=n=>{const a=Math.abs(n);return(n<0?'-':'')+'$'+(a>=1e9?(a/1e9).toFixed(1)+' MM':a>=1e6?(a/1e6).toFixed(a<1e8?1:0)+' M':nf(a))};
const pct=n=>(n*100).toFixed(1)+'%';
const kpi=(l,v,s)=>`<div class=k><small>${l}</small><b>${v}</b><em>${s||'&nbsp;'}</em></div>`;
const card=(t,h,b,c)=>`<section class="card ${c||''}"><h3>${t}</h3><p class=h>${h||''}</p>${b}</section>`;
const bars=(it,f=nf,n=12)=>{it=it.slice().sort((a,b)=>b[1]-a[1]).slice(0,n);const m=Math.max(...it.map(x=>x[1]),1e-9);return it.map(([k,v])=>`<div class=b><span class=bl title="${k}">${k}</span><span class=bt><i style="width:${Math.max(v/m*100,0)}%"></i></span><b>${f(v)}</b></div>`).join('')||'<p class=h>Sin datos</p>'};
const donut=(it,f)=>{it=it.slice().sort((a,b)=>b[1]-a[1]);const t=sum(it,x=>x[1])||1;let a=0;const sg=it.map(([k,v],i)=>{const s=a;a+=v/t*100;return`${P[i%8]} ${s}% ${a}%`});return`<div class=dn><div class=ring style="background:conic-gradient(${sg.join(',')||'#ddd 0 100%'})"></div><ul>${it.map(([k,v],i)=>`<li><i style="background:${P[i%8]}"></i>${k} <b>${(v/t*100).toFixed(0)}%</b> <small>${f?f(v):nf(v)}</small></li>`).join('')}</ul></div>`};
const line=(lb,se,f=money)=>{const W=640,H=230,p=62,all=se.flatMap(s=>s.v),mx=Math.max(...all,1),mn=Math.min(0,...all);const x=i=>p+i*(W-p-12)/(lb.length-1||1),y=v=>H-26-(v-mn)/(mx-mn||1)*(H-46);let g='';for(let i=0;i<=4;i++){const v=mn+(mx-mn)*i/4;g+=`<line x1=${p} x2=${W-12} y1=${y(v)} y2=${y(v)} class=gr /><text x=${p-6} y=${y(v)+3} text-anchor=end class=ax>${f(v)}</text>`}lb.forEach((l,i)=>g+=`<text x=${x(i)} y=${H-8} text-anchor=middle class=ax>${l}</text>`);se.forEach((s,j)=>g+=`<polyline fill=none stroke="${P[j]}" stroke-width=2.5 points="${s.v.map((v,i)=>x(i)+','+y(v)).join(' ')}"/>`);return`<svg viewBox="0 0 ${W} ${H}">${g}</svg><div class=lg>${se.map((s,j)=>`<span><i style="background:${P[j]}"></i>${s.n}</span>`).join('')}</div>`};
const tbl=(rows,cols,max=15)=>`<div class=tw><table><thead><tr>${cols.map(c=>`<th class="${c[2]||''}">${c[0]}</th>`).join('')}</tr></thead><tbody>${rows.slice(0,max).map(r=>`<tr class="${r._c||''}" ${r._o?`onclick="${r._o}"`:''}>${cols.map(c=>`<td class="${c[2]||''}">${c[1](r)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
const MES=[...new Set(D.Finanzas_Mensual.map(r=>r.Mes.slice(0,7)))].sort(),ML=MES.map(m=>['ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'][+m.slice(5)-1]);
const mser=(a,k,f)=>MES.map(m=>sum(a.filter(r=>r[k].startsWith(m)),f));
const ING=r=>r.Ingresos_Intereses_COP+r.Ingresos_Comisiones_COP+r.Otros_Ingresos_COP;
const GAS=r=>r.Gasto_Intereses_Depósitos_COP+r.Gasto_Nómina_COP+r.Provisiones_COP+r.Gastos_Tecnología_COP+r.Gastos_Operativos_COP+r.Impuestos_COP;
const EFI=a=>sum(a,r=>r.Gasto_Nómina_COP+r.Gastos_Tecnología_COP+r.Gastos_Operativos_COP)/(sum(a,ING)||1);
const mora=a=>sum(a.filter(r=>r.Días_Mora>30),r=>r.Saldo_Capital_COP)/(sum(a,r=>r.Saldo_Capital_COP)||1);
const G=x=>`<div class=g>${x}</div>`,K=x=>`<div class=kp>${x}</div>`;


const vbars=(it,inside)=>{const mx=Math.max(...it.map(x=>x.v),1e-9);return`<div class=vbc>${it.map(x=>`<div class=vc><div class=vv>${money(x.v)}</div><button class="${x.sel?'sel':''}" style="height:${Math.max(x.v/mx*86,2)}%" onclick="${x.fn}" title="${x.title}" aria-label="${x.title}">${inside?`<span>${x.name}</span>`:''}</button></div>`).join('')}</div><div class=vl>${it.map(x=>`<span title="${x.title}">${inside?'':x.name}</span>`).join('')}</div>`};
const ST={},gs=k=>ST[k]||(ST[k]={v:null,a:'',t:false});
function sv(k,v){gs(k).v=v;draw()}function sa(k,a){const q=gs(k);q.a=q.a===a?'':a;draw()}function st(k){const q=gs(k);q.t=!q.t;draw()}
const segB=(k,VS)=>{const q=gs(k);if(!q.v)q.v=VS[0][0];return`<div class=seg>${VS.map(([i,l])=>`<button class="${q.v===i?'on':''}" onclick="sv('${k}','${i}')">${l}</button>`).join('')}</div>`};
const ficha=(k,VS,dat,V)=>card(VS.find(x=>x[0]===gs(k).v)[1],dat[gs(k).v],V[gs(k).v](),'fi');
const sh=(t,k,l)=>`<div class=sh><h3>${t}</h3>${l?`<button class=tg onclick="st('${k}')">${l}</button>`:''}</div>`;
const acc=(k,gr,cols,fn,max=150)=>`<div class=al>${gr.map(g=>{const op=gs(k).a===g.k;return`<div class="ac ${op?'op':''}"><button class=ah onclick="sa('${k}','${g.k}')"><b>${g.k}</b><span>${g.sub}</span></button>`+(op?(g.rows.length?tbl(g.rows.map(r=>({...r,_c:'cl',_o:`${g.fn||fn}('${r._id}')`})),g.cols||cols,max)+(g.rows.length>max?`<p class=h style="padding:8px 12px">Se muestran los primeros ${max} de ${nf(g.rows.length)}.</p>`:''):'<p class=h style="padding:12px 14px">No hay registros.</p>'):'')+'</div>'}).join('')}</div>`;
const cards=(it)=>`<div class=al>${it.map(([b,t,sub,fn])=>`<div class="ac ${b?'op':''}" style="grid-column:auto"><button class=ah onclick="${fn}"><b>${t}</b><span>${sub}</span></button></div>`).join('')}</div>`;
const fld=(l,v)=>`<div><small>${l}</small><b>${v}</b></div>`,dfs=(t,a)=>`<h4>${t}</h4><div class=df>${a.map(([l,v])=>fld(l,v)).join('')}</div>`;
const cmp=(l,v,r,f,rl)=>{const m=Math.max(v,r,1e-9);return`<div class=cm><span>${l}</span><div><div class=bt><i style="width:${v/m*100}%"></i></div><small>Este caso: <b>${f(v)}</b></small></div><div><div class=bt><i style="width:${r/m*100}%;background:#6b7fa6"></i></div><small>${rl}: ${f(r)}</small></div></div>`};
const hdr=(av,t,sub,tag)=>`<div class=hd><div class=av>${av}</div><div><h3>${t}</h3><p class=h>${sub}</p>${tag||''}</div></div>`;
const mo=h=>{$('#fc').innerHTML=`<button class=x onclick="cl()" aria-label=Cerrar>&times;</button>`+h;$('#md').classList.add('on')};
const vr=(a,b)=>b?(a-b)/Math.abs(b):0,sg=v=>(v>=0?'+':'')+pct(v),go=(t,l)=>`<p><button class=tg onclick="show('${t}')">Ver detalle en ${l}</button></p>`;
const MF=['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
const DEP={},CRE={},CMO={},CS={};D.Cuentas.forEach(x=>DEP[x.ID_Cliente]=(DEP[x.ID_Cliente]||0)+x.Saldo_COP);D.Creditos.forEach(x=>{CRE[x.ID_Cliente]=(CRE[x.ID_Cliente]||0)+x.Saldo_Capital_COP;if(x.Días_Mora>30)CMO[x.ID_Cliente]=1});D.Clientes.forEach(x=>CS[x.ID_Cliente]=x);
const agg=id=>{const em=D.Empleados.filter(e=>e.ID_Sede===id&&e.Estado==='Activo'),cl=D.Clientes.filter(x=>x.ID_Sede===id),cr=D.Creditos.filter(x=>x.ID_Sede===id),f=D.Finanzas_Mensual.filter(x=>x.ID_Sede===id),i=D.Riesgo_Cumplimiento.filter(x=>x.ID_Sede===id);return{em,cl,cr,f,i,dep:sum(D.Cuentas.filter(x=>x.ID_Sede===id&&x.Estado==='Activa'),x=>x.Saldo_COP),cart:sum(cr,x=>x.Saldo_Capital_COP),mo:mora(cr),ut:sum(f,r=>r.Utilidad_Neta_COP),ing:sum(f,ING),ef:EFI(f)}};
function fsd(id){const A=agg(id),sd=sede[id],L=D.Sedes.map(x=>agg(x.ID_Sede)),av=f=>avg(L,f);
 mo(hdr(sd.Ciudad.slice(0,2),sd.Nombre_Sede,sd.Tipo+' · '+sd.Departamento)+dfs('Datos de la sede',[['Región',sd.Región],['Apertura',sd.Año_Apertura],['Área',nf(sd['Área_m2'])+' m²'],['Cajeros automáticos',sd.Cajeros_Automáticos],['Puestos de atención',sd.Puestos_Atención]])+dfs('Equipo',[['Empleados activos',A.em.length],['Nómina mensual',money(sum(A.em,e=>e.Salario_Mensual_COP))],['Antigüedad promedio',avg(A.em,e=>e.Antigüedad_Años).toFixed(1)+' años']])+dfs('Clientes y cartera',[['Clientes',A.cl.length],['Depósitos activos',money(A.dep)],['Cartera',money(A.cart)],['Mora >30 días',pct(A.mo)],['Provisión',money(sum(A.cr,x=>x.Provisión_COP))]])+dfs('Resultados 2026',[['Ingresos',money(A.ing)],['Utilidad neta',money(A.ut)],['Eficiencia',pct(A.ef)],['Incidentes',A.i.length+' ('+A.i.filter(x=>x.Estado!=='Cerrado').length+' abiertos)']])+'<h4>Comparada con el promedio de las sedes</h4>'+cmp('Cartera',A.cart,av(x=>x.cart),money,'Promedio')+cmp('Utilidad',A.ut,av(x=>x.ut),money,'Promedio')+cmp('Mora',A.mo,av(x=>x.mo),pct,'Promedio')+`<p style="margin-top:14px"><button class=tg onclick="setS('${id}');cl()">Filtrar todo el panel por esta sede</button></p>`)}
function fmes(i){const f=fl(D.Finanzas_Mensual,'ID_Sede'),m=MES[i],P=i?MES[i-1]:null,g=(q,fn)=>sum(f.filter(r=>r.Mes.startsWith(q)),fn);
 const R=[['Ingresos por intereses',r=>r.Ingresos_Intereses_COP],['Ingresos por comisiones',r=>r.Ingresos_Comisiones_COP],['Otros ingresos',r=>r.Otros_Ingresos_COP],['Intereses pagados a depositantes',r=>r.Gasto_Intereses_Depósitos_COP],['Nómina',r=>r.Gasto_Nómina_COP],['Provisiones',r=>r.Provisiones_COP],['Tecnología',r=>r.Gastos_Tecnología_COP],['Operativos',r=>r.Gastos_Operativos_COP],['Impuestos',r=>r.Impuestos_COP],['Utilidad neta',r=>r.Utilidad_Neta_COP]].map(([l,fn])=>({l,v:g(m,fn),p:P?g(P,fn):null}));
 mo(hdr('$',MF[+m.slice(5)-1][0].toUpperCase()+MF[+m.slice(5)-1].slice(1)+' 2026','Estado de resultados'+(S?' · '+sede[S].Nombre_Sede:' · todas las sedes'))+dfs('Resumen del mes',[['Ingresos',money(g(m,ING))],['Gastos',money(g(m,GAS))],['Utilidad neta',money(g(m,r=>r.Utilidad_Neta_COP))],['Eficiencia',pct(EFI(f.filter(r=>r.Mes.startsWith(m))))]])+'<h4>Detalle y variación contra el mes anterior</h4>'+tbl(R,[['Concepto',r=>r.l],['Este mes',r=>money(r.v),'n'],['Mes anterior',r=>r.p==null?'-':money(r.p),'n'],['Variación',r=>r.p==null?'-':sg(vr(r.v,r.p)),'n']],12)+'<h4>Por sede en este mes</h4>'+tbl(D.Sedes.map(sd=>{const q=D.Finanzas_Mensual.filter(r=>r.ID_Sede===sd.ID_Sede&&r.Mes.startsWith(m));return{c:sd.Ciudad,i:sum(q,ING),u:sum(q,r=>r.Utilidad_Neta_COP),e:EFI(q)}}),[['Sede',r=>r.c],['Ingresos',r=>money(r.i),'n'],['Utilidad',r=>money(r.u),'n'],['Eficiencia',r=>pct(r.e),'n']],8))}
function fsf(id){const f=D.Finanzas_Mensual.filter(r=>r.ID_Sede===id),sd=sede[id],u=f.map(r=>[r.Mes.slice(0,7),r.Utilidad_Neta_COP]).sort((a,b)=>b[1]-a[1]),L=D.Sedes.map(x=>D.Finanzas_Mensual.filter(r=>r.ID_Sede===x.ID_Sede));
 mo(hdr(sd.Ciudad.slice(0,2),sd.Nombre_Sede,'Resultados financieros 2026')+dfs('Año completo',[['Ingresos',money(sum(f,ING))],['Gastos',money(sum(f,GAS))],['Utilidad neta',money(sum(f,r=>r.Utilidad_Neta_COP))],['Margen neto',pct(sum(f,r=>r.Utilidad_Neta_COP)/(sum(f,ING)||1))],['Eficiencia',pct(EFI(f))],['Mejor mes',MF[+u[0][0].slice(5)-1]+' ('+money(u[0][1])+')'],['Peor mes',MF[+u[u.length-1][0].slice(5)-1]+' ('+money(u[u.length-1][1])+')']])+'<h4>Dónde se van los gastos</h4>'+bars([['Intereses de depósitos',sum(f,r=>r.Gasto_Intereses_Depósitos_COP)],['Nómina',sum(f,r=>r.Gasto_Nómina_COP)],['Provisiones',sum(f,r=>r.Provisiones_COP)],['Tecnología',sum(f,r=>r.Gastos_Tecnología_COP)],['Operativos',sum(f,r=>r.Gastos_Operativos_COP)],['Impuestos',sum(f,r=>r.Impuestos_COP)]],money)+'<h4>Comparada con el promedio de las sedes</h4>'+cmp('Ingresos',sum(f,ING),avg(L,x=>sum(x,ING)),money,'Promedio')+cmp('Eficiencia',EFI(f),avg(L,EFI),pct,'Promedio'))}
function cli(id){const c=CS[id],A=D.Cuentas.filter(x=>x.ID_Cliente===id),R=D.Creditos.filter(x=>x.ID_Cliente===id),G_=D.Clientes.filter(x=>x.Segmento===c.Segmento);
 mo(hdr(c.Nombre_Cliente.split(' ').slice(0,2).map(w=>w[0]).join(''),c.Nombre_Cliente,c.Segmento+' · '+c.ID_Cliente,`<span class="tag ${c.Estado==='Activo'?'ok':'bad'}">${c.Estado}</span>`)+dfs('Relación con el banco',[['Sede',sede[c.ID_Sede].Nombre_Sede],['Vinculación',c.Fecha_Vinculación],['Canal preferido',c.Canal_Preferido],['Banca digital',c.Usa_Banca_Digital],['Documento',c.Tipo_Doc],['Ocupación',c.Ocupación]])+dfs('Perfil financiero',[['Ingreso anual',money(c.Ingreso_Anual_COP)],['Score crediticio',c.Score_Crediticio],['Nivel de riesgo',c.Nivel_Riesgo],['Depósitos',money(DEP[id]||0)],['Deuda con el banco',money(CRE[id]||0)]])+`<h4>Cuentas (${A.length})</h4>`+(A.length?tbl(A,[['Cuenta',x=>x.ID_Cuenta],['Producto',x=>x.Tipo_Producto],['Saldo',x=>money(x.Saldo_COP),'n'],['Estado',x=>x.Estado]],10):'<p class=h>Sin cuentas.</p>')+`<h4>Créditos (${R.length})</h4>`+(R.length?tbl(R.map(x=>({...x,_c:'cl',_o:`cr('${x.ID_Crédito}')`})),[['Crédito',x=>x.ID_Crédito],['Producto',x=>x.Producto],['Saldo',x=>money(x.Saldo_Capital_COP),'n'],['Días mora',x=>x.Días_Mora,'n']],10):'<p class=h>Sin créditos.</p>')+`<h4>Comparado con su segmento</h4>`+cmp('Score',c.Score_Crediticio,avg(G_,x=>x.Score_Crediticio),nf,'Promedio')+cmp('Ingreso anual',c.Ingreso_Anual_COP,avg(G_,x=>x.Ingreso_Anual_COP),money,'Promedio')+cmp('Depósitos',DEP[id]||0,avg(G_,x=>DEP[x.ID_Cliente]||0),money,'Promedio'))}
function inc(id){const x=D.Riesgo_Cumplimiento.find(r=>r.ID_Incidente===id),T=D.Riesgo_Cumplimiento.filter(r=>r.Tipo_Evento===x.Tipo_Evento);
 mo(hdr('!',x.Tipo_Evento,x.ID_Incidente+' · '+x.Categoría,`<span class="tag ${x.Severidad==='Crítico'||x.Severidad==='Alto'?'bad':''}">${x.Severidad}</span> <small>${x.Estado}</small>`)+dfs('Detalle',[['Sede',sede[x.ID_Sede].Nombre_Sede],['Fecha',x.Fecha],['Pérdida estimada',money(x.Pérdida_Estimada_COP)],['Días de resolución',x.Días_Resolución],['Estado',x.Estado],['Categoría',x.Categoría]])+'<h4>Comparado con otros incidentes del mismo tipo</h4>'+cmp('Pérdida',x.Pérdida_Estimada_COP,avg(T,r=>r.Pérdida_Estimada_COP),money,'Promedio')+cmp('Días de resolución',x.Días_Resolución,avg(T,r=>r.Días_Resolución),v=>v.toFixed(0),'Promedio'))}
function ftx(id){const x=D.Transacciones.find(r=>r.ID_Transacción===id),C=D.Transacciones.filter(r=>r.Canal===x.Canal),c=CS[x.ID_Cliente];
 mo(hdr('TX',x.Tipo,x.ID_Transacción+' · '+x.Canal,`<span class="tag ${x.Marca_Fraude_Sospechoso==1?'bad':'ok'}">${x.Marca_Fraude_Sospechoso==1?'Sospechosa de fraude':x.Estado}</span>`)+dfs('Detalle',[['Fecha',x.Fecha],['Monto',money(x.Monto_COP)],['Comisión',money(x['Comisión_COP'])],['Estado',x.Estado],['Sede',sede[x.ID_Sede].Nombre_Sede],['Cuenta',x.ID_Cuenta]])+dfs('Cliente',[['Nombre',c.Nombre_Cliente],['Segmento',c.Segmento],['Score',c.Score_Crediticio],['Nivel de riesgo',c.Nivel_Riesgo]])+'<h4>Comparada con su canal</h4>'+cmp('Monto',x.Monto_COP,avg(C,r=>r.Monto_COP),money,'Promedio del canal')+`<p style="margin-top:14px"><button class=tg onclick="cli('${x.ID_Cliente}')">Ver ficha del cliente</button></p>`)}
const TABS={
resumen:{t:'Resumen general',d:'Una mirada al banco. Elige un tema, y abre una sede para ver su ficha completa.',r(){
 const k='resumen',emp=fl(D.Empleados,'ID_Sede').filter(e=>e.Estado==='Activo'),cli_=fl(D.Clientes,'ID_Sede'),cr_=fl(D.Creditos,'ID_Sede'),fi=fl(D.Finanzas_Mensual,'ID_Sede'),dep=fl(D.Cuentas,'ID_Sede').filter(c=>c.Estado==='Activa'),ic=fl(D.Riesgo_Cumplimiento,'ID_Sede');
 const ut=sum(fi,r=>r.Utilidad_Neta_COP),ing=sum(fi,ING),tot=sum(cr_,x=>x.Saldo_Capital_COP),ab=ic.filter(i=>i.Estado!=='Cerrado'),sd=D.Sedes.map(s=>({s,...agg(s.ID_Sede)})),best=f=>sd.slice().sort((x,y)=>f(y)-f(x))[0];
 const VS=[['ren','Rentabilidad'],['car','Cartera'],['per','Personas'],['cli','Clientes'],['rie','Riesgos']];
 const V={ren:()=>ins([`Utilidad neta anual de <b>${money(ut)}</b>, un ${pct(ut/(ing||1))} de los ingresos (${money(ing)}).`,`Eficiencia ${pct(EFI(fi))}: de cada $100 que entran, $${(EFI(fi)*100).toFixed(0)} se van en nómina, tecnología y operación.`,`La sede más rentable es <b>${best(x=>x.ut).s.Ciudad}</b>.`])+line(ML,[{n:'Ingresos',v:mser(fi,'Mes',ING)},{n:'Gastos',v:mser(fi,'Mes',GAS)},{n:'Utilidad neta',v:mser(fi,'Mes',r=>r.Utilidad_Neta_COP)}])+go('finanzas','Finanzas'),
 car:()=>ins([`Cartera de <b>${money(tot)}</b> en ${nf(cr_.length)} créditos.`,`La mora mayor a 30 días es ${pct(mora(cr_))} del saldo, y las provisiones suman ${money(sum(cr_,x=>x.Provisión_COP))}.`])+bars(grp(cr_,'Producto',x=>x.Saldo_Capital_COP),money,7)+go('cartera','Cartera y riesgo de crédito'),
 per:()=>ins([`<b>${nf(emp.length)}</b> empleados activos con una nómina de ${money(sum(emp,e=>e.Salario_Mensual_COP))} al mes.`,`Antigüedad promedio ${avg(emp,e=>e.Antigüedad_Años).toFixed(1)} años; edad promedio ${avg(emp,e=>e.Edad).toFixed(1)}.`])+bars(grp(emp,'Área'),nf,9)+go('personal','Personal'),
 cli:()=>ins([`<b>${nf(cli_.length)}</b> clientes, ${pct(cli_.filter(c=>c.Estado==='Activo').length/(cli_.length||1))} activos.`,`${pct(cli_.filter(c=>c.Usa_Banca_Digital==='Sí').length/(cli_.length||1))} usa banca digital. Depósitos activos: ${money(sum(dep,x=>x.Saldo_COP))}.`])+donut(grp(cli_,'Segmento'))+go('clientes','Clientes y productos'),
 rie:()=>ins([`<b>${ab.length}</b> incidentes siguen abiertos de ${ic.length} registrados.`,`Pérdida estimada total: ${money(sum(ic,i=>i.Pérdida_Estimada_COP))}; críticos: ${ic.filter(i=>i.Severidad==='Crítico').length}.`])+bars(grp(ic,'Tipo_Evento'),nf,8)+go('operaciones','Transacciones e incidentes')};
 const dat={ren:'Cuánto gana el banco y qué tan eficiente es',car:'Qué se ha prestado y cómo se paga',per:'Cuántas personas trabajan y cuánto cuestan',cli:'Quiénes son los clientes y cuánto depositan',rie:'Eventos de fraude, fallas y cumplimiento'};
 return K(kpi('Utilidad neta anual',money(ut),'Eficiencia '+pct(EFI(fi)))+kpi('Cartera de créditos',money(tot),'Mora > 30 días: '+pct(mora(cr_)))+kpi('Depósitos activos',money(sum(dep,x=>x.Saldo_COP)),nf(dep.length)+' cuentas')+kpi('Empleados activos',nf(emp.length),'Nómina mensual '+money(sum(emp,e=>e.Salario_Mensual_COP)))+kpi('Clientes',nf(cli_.length),'Activos: '+nf(cli_.filter(c=>c.Estado==='Activo').length))+kpi('Incidentes abiertos',nf(ab.length),'De '+nf(ic.length)+' registrados'))
 +segB(k,VS)+ficha(k,VS,dat,V)+sh('Sedes')+`<div class=al>${sd.map(x=>`<div class="ac ${S===x.s.ID_Sede?'op':''}" style="grid-column:auto"><button class=ah onclick="fsd('${x.s.ID_Sede}')"><b>${x.s.Nombre_Sede}</b><span>Utilidad ${money(x.ut)} · mora ${pct(x.mo)} · ${x.em.length} empleados</span></button></div>`).join('')}</div>`}},
personal:{t:'Personal',d:'Elige un tema para ver su ficha, abre un área para ver a su gente y haz clic en una persona para ver su ficha.',r(){
 const a=fl(D.Empleados,'ID_Sede'),ac=a.filter(e=>e.Estado==='Activo'),tot=ac.length||1,sal=e=>e.Salario_Mensual_COP,avS=L=>avg(L,sal);
 const top=it=>it.slice().sort((x,y)=>y[1]-x[1])[0]||['-',0],areas=grp(ac,'Área');
 const sl=ac.map(sal).sort((x,y)=>x-y),med=sl[Math.floor(sl.length/2)]||0,ages=ac.map(e=>e.Edad);
 const VS=[['areas','Áreas'],['sedes','Sedes'],['contrato','Contratos'],['genero','Género y edad'],['educ','Educación'],['sal','Salarios']];
 const V={
 areas(){const t=top(areas),h=top(areas.map(([k])=>[k,avS(ac.filter(e=>e.Área===k))]));
  return ins([`<b>${t[0]}</b> es el área más grande: ${t[1]} personas (${pct(t[1]/tot)} del equipo).`,`<b>${h[0]}</b> tiene el salario promedio más alto: ${money(h[1])} al mes.`])+tbl(areas.sort((x,y)=>y[1]-x[1]).map(([k,n])=>{const L=ac.filter(e=>e.Área===k);return{k,n,p:n/tot,s:avS(L),an:avg(L,e=>e.Antigüedad_Años)}}),[['Área',r=>r.k],['Personas',r=>r.n,'n'],['% del equipo',r=>pct(r.p),'n'],['Salario promedio',r=>money(r.s),'n'],['Antigüedad prom.',r=>r.an.toFixed(1)+' años','n']])},
 sedes(){const g=grp(ac,'ID_Sede'),t=top(g);
  return ins([S?`Estás viendo solo <b>${sede[S].Nombre_Sede}</b>. Quita el filtro de sede para comparar.`:`<b>${sede[t[0]].Nombre_Sede}</b> concentra ${t[1]} personas (${pct(t[1]/tot)}).`,`La nómina mensual de ${S?'la sede':'todas las sedes'} es ${money(sum(ac,sal))}.`])+tbl(g.sort((x,y)=>y[1]-x[1]).map(([k,n])=>{const L=ac.filter(e=>e.ID_Sede===k);return{k,n,nom:sum(L,sal),s:avS(L)}}),[['Sede',r=>sede[r.k].Nombre_Sede],['Ciudad',r=>sede[r.k].Ciudad],['Personas',r=>r.n,'n'],['Nómina mensual',r=>money(r.nom),'n'],['Salario promedio',r=>money(r.s),'n']])},
 contrato(){const g=grp(ac,'Tipo_Contrato'),ind=(g.find(x=>x[0]==='Indefinido')||[0,0])[1];
  return ins([`${pct(ind/tot)} del equipo tiene contrato <b>indefinido</b>.`,`Hay ${(g.find(x=>x[0]==='Fijo')||[0,0])[1]} personas a término fijo y ${(g.find(x=>x[0]==='Aprendizaje')||[0,0])[1]} aprendices.`])+donut(g)},
 genero(){const m=ac.filter(e=>e.Género==='F').length;
  return ins([`Mujeres: <b>${pct(m/tot)}</b> del equipo. Hombres: ${pct(1-m/tot)}.`,`Edad promedio ${avg(ac,e=>e.Edad).toFixed(1)} años; la persona más joven tiene ${Math.min(...ages)} y la mayor ${Math.max(...ages)}.`])+G(card('Distribución por género','',donut(grp(ac.map(e=>({g:e.Género==='F'?'Mujeres':'Hombres'})),'g')))+card('% de mujeres por área','Qué tan equilibrada está cada área',bars(areas.map(([k,n])=>[k,ac.filter(e=>e.Área===k&&e.Género==='F').length/n]),pct)))},
 educ(){const g=grp(ac,'Nivel_Educativo'),pg=ac.filter(e=>e.Nivel_Educativo==='Maestría'||e.Nivel_Educativo==='Especialización').length;
  return ins([`${pct(pg/tot)} del equipo tiene especialización o maestría.`,`El nivel más común es <b>${top(g)[0]}</b>.`])+G(card('Personas por nivel','',donut(g))+card('Salario promedio por nivel','A más estudio, ¿más salario?',bars(g.map(([k])=>[k,avS(ac.filter(e=>e.Nivel_Educativo===k))]),money)))},
 sal(){const cg=grp(ac,'Cargo').map(([k])=>[k,avS(ac.filter(e=>e.Cargo===k))]);
  return ins([`Salario más bajo: ${money(sl[0]||0)}; más alto: ${money(sl[sl.length-1]||0)}. Mediana: ${money(med)}.`,`El cargo mejor pagado en promedio es <b>${top(cg)[0]}</b> (${money(top(cg)[1])}).`])+card('Salario promedio por cargo','Los 10 cargos mejor pagados, mensual',bars(cg,money,10))}};
 const dat={areas:'Cuánta gente tiene cada área y cuánto gana',sedes:'Cómo se reparte el equipo entre sedes',contrato:'Qué tan estable es la vinculación',genero:'Composición del equipo por género y edad',educ:'Formación del equipo y su relación con el salario',sal:'Rango y distribución de los salarios'};
 const lst=areas.sort((x,y)=>y[1]-x[1]).map(([k,n])=>{const base=(PR?a:ac).filter(e=>e.Área===k).sort((x,y)=>sal(y)-sal(x)),op=PA===k;
  return`<div class="ac ${op?'op':''}"><button class=ah onclick="setA('${k}')"><b>${k}</b><span>${n} personas · promedio ${money(avS(ac.filter(e=>e.Área===k)))}</span></button>`+(op?tbl(base.map(e=>({...e,_c:'cl',_o:`emp('${e.ID_Empleado}')`})),[['Empleado',e=>e.Nombre+' '+e.Apellidos+(e.Estado!=='Activo'?' <span class="tag bad">Retirado</span>':'')],['Cargo',e=>e.Cargo],['Sede',e=>sede[e.ID_Sede].Ciudad],['Salario',e=>money(sal(e)),'n'],['Antigüedad',e=>e.Antigüedad_Años.toFixed(1)+' años','n']],200):'')+'</div>'}).join('');
 return K(kpi('Empleados activos',nf(ac.length),'Retirados: '+(a.length-ac.length))+kpi('Nómina mensual',money(sum(ac,sal)),'Promedio '+money(avS(ac)))+kpi('Edad promedio',avg(ac,e=>e.Edad).toFixed(1)+' años','')+kpi('Antigüedad promedio',avg(ac,e=>e.Antigüedad_Años).toFixed(1)+' años',''))
 +`<div class=seg>${VS.map(([k,l])=>`<button class="${PV===k?'on':''}" onclick="setV('${k}')">${l}</button>`).join('')}</div>`
 +card(VS.find(x=>x[0]===PV)[1],dat[PV],V[PV](),'fi')
 +`<div class=sh><h3>Empleados por área</h3><button class=tg onclick="togR()">${PR?'Ocultar':'Incluir'} retirados</button></div><div class=al>${lst}</div>`}},
talento:{t:'Talento humano',d:'Elige un tema para ver su ficha, abre un grupo de personas y haz clic en alguien para ver su ficha.',r(){
 const k='talento',a=fl(D.Talento_Humano,'sede'),ac=a.filter(t=>t.estado==='Activo'),ret=a.filter(t=>t.estado!=='Activo'),lv=t=>t[CAL]>=4.5?'Sobresaliente':t[CAL]>=4?'Alto':t[CAL]>=3.5?'Adecuado':'Por mejorar';
 const ar=[...new Set(ac.map(t=>t.area))],by=f=>ar.map(q=>[q,avg(ac.filter(t=>t.area===q),f)]),top=it=>it.slice().sort((x,y)=>y[1]-x[1])[0]||['-',0],low=it=>it.slice().sort((x,y)=>x[1]-y[1])[0]||['-',0],n=ac.length||1;
 const VS=[['des','Desempeño'],['cli','Clima y ausentismo'],['cap','Capacitación'],['rot','Rotación'],['bon','Bonos y costos'],['pot','Potencial']];
 const V={des(){const g=grp(ac.map(t=>({l:lv(t)})),'l'),sa=g.filter(x=>x[0]==='Sobresaliente'||x[0]==='Alto').reduce((s,x)=>s+x[1],0),t=top(by(x=>x[CAL]));
  return ins([`Calificación promedio <b>${avg(ac,x=>x[CAL]).toFixed(2)}</b> sobre 5; ${pct(sa/n)} de las personas tiene nivel alto o sobresaliente.`,`<b>${t[0]}</b> es el área con mejor desempeño (${t[1].toFixed(2)}).`])+G(card('Personas por nivel','',donut(g))+card('Desempeño por área','Promedio de 1 a 5',bars(by(x=>x[CAL]),v=>v.toFixed(2))))},
 cli(){const t=top(by(x=>x.Días_Ausentismo));
  return ins([`Clima laboral promedio <b>${avg(ac,x=>x[CLI]).toFixed(2)}</b> sobre 5. Ausentismo promedio ${avg(ac,x=>x.Días_Ausentismo).toFixed(1)} días por persona.`,`<b>${t[0]}</b> tiene el mayor ausentismo (${t[1].toFixed(1)} días).`])+G(card('Clima por área','De 1 a 5',bars(by(x=>x[CLI]),v=>v.toFixed(2)))+card('Ausentismo por área','Días promedio',bars(by(x=>x.Días_Ausentismo),v=>v.toFixed(1))))},
 cap(){const h=ac.filter(x=>x.Horas_Capacitación>=40),l=ac.filter(x=>x.Horas_Capacitación<40);
  return ins([`Cada persona recibió en promedio <b>${avg(ac,x=>x.Horas_Capacitación).toFixed(0)} horas</b> de capacitación.`,`Quienes tienen 40 horas o más tienen desempeño promedio ${avg(h,x=>x[CAL]).toFixed(2)}, frente a ${avg(l,x=>x[CAL]).toFixed(2)} de quienes tienen menos.`])+card('Horas por área','Promedio por persona',bars(by(x=>x.Horas_Capacitación),v=>v.toFixed(0)+' h'))},
 rot(){const al=[...new Set(a.map(t=>t.area))];
  return ins([`Rotación de <b>${pct(ret.length/(a.length||1))}</b>: ${ret.length} personas se han retirado.`,`Motivo más frecuente: <b>${top(grp(ret,'Motivo_Retiro'))[0]}</b>.`])+G(card('Motivos de retiro','',bars(grp(ret,'Motivo_Retiro')))+card('Rotación por área','Retirados sobre el total del área',bars(al.map(q=>[q,a.filter(t=>t.area===q&&t.estado!=='Activo').length/a.filter(t=>t.area===q).length]),pct)))},
 bon(){const b=sum(ac,x=>x.Bono_Desempeño_COP),c=sum(ac,x=>x.Costo_Empleador_Anual_COP);
  return ins([`El costo anual del personal activo es <b>${money(c)}</b>, de los cuales ${money(b)} son bonos (${pct(b/(c||1))}).`,`Solo ${ac.filter(x=>x.Bono_Desempeño_COP>0).length} personas recibieron bono por desempeño.`])+card('Costo anual por área','Salarios, prestaciones y bonos',bars(ar.map(q=>[q,sum(ac.filter(t=>t.area===q),x=>x.Costo_Empleador_Anual_COP)]),money))},
 pot(){const hp=ac.filter(x=>x.Potencial==='Alto'),hq=hp.filter(x=>x[CAL]>=4);
  return ins([`${pct(hp.length/n)} de las personas tiene potencial <b>alto</b> (${hp.length}).`,`${hq.length} de ellas ya tienen desempeño de 4.0 o más: son candidatas a promoción.`])+donut(grp(ac,'Potencial'))}};
 const dat={des:'Cómo califican las evaluaciones del año',cli:'Satisfacción y ausencias del equipo',cap:'Formación recibida y su relación con el desempeño',rot:'Quién se va, de dónde y por qué',bon:'Lo que cuesta el equipo y cuánto se paga en bonos',pot:'Quién puede crecer dentro del banco'};
 const row=t=>({...E[t.ID_Empleado],...t,_id:t.ID_Empleado}),cols=[['Empleado',e=>e.Nombre+' '+e.Apellidos],['Área',e=>e.Área],['Cargo',e=>e.Cargo],['Desempeño',e=>e[CAL].toFixed(1),'n'],['Clima',e=>e[CLI].toFixed(1),'n'],['Horas cap.',e=>e.Horas_Capacitación,'n'],['Ausencias',e=>e.Días_Ausentismo,'n']];
 const gr=['Sobresaliente','Alto','Adecuado','Por mejorar'].map(l=>{const L=ac.filter(t=>lv(t)===l).sort((x,y)=>y[CAL]-x[CAL]);return{k:l,sub:L.length+' personas',rows:L.map(row)}}).concat([{k:'Retirados',sub:ret.length+' personas',rows:ret.map(row)}]);
 return K(kpi('Desempeño promedio',avg(ac,t=>t[CAL]).toFixed(2),'Escala 1 a 5')+kpi('Clima laboral',avg(ac,t=>t[CLI]).toFixed(2),'Escala 1 a 5')+kpi('Rotación',pct(ret.length/(a.length||1)),nf(ret.length)+' retiros')+kpi('Capacitación',avg(ac,t=>t.Horas_Capacitación).toFixed(0)+' h','Promedio por persona'))
 +segB(k,VS)+ficha(k,VS,dat,V)+sh('Personas por nivel de desempeño')+acc(k,gr,cols,'emp')}},
clientes:{t:'Clientes y productos',d:'Elige un tema para ver su ficha, abre un segmento y haz clic en un cliente para ver su ficha.',r(){
 const k='clientes',c=fl(D.Clientes,'ID_Sede'),ct=fl(D.Cuentas,'ID_Sede'),cr_=fl(D.Creditos,'ID_Sede'),n=c.length||1,dg=L=>L.filter(x=>x.Usa_Banca_Digital==='Sí').length/(L.length||1),top=it=>it.slice().sort((x,y)=>y[1]-x[1])[0]||['-',0],sg_=[...new Set(c.map(x=>x.Segmento))];
 const VS=[['seg','Segmentos'],['can','Canales'],['rie','Riesgo y score'],['dep','Depósitos'],['sed','Sedes'],['ing','Ingresos']];
 const V={seg(){const t=top(grp(c,'Segmento'));return ins([`<b>${t[0]}</b> es el segmento más grande: ${t[1]} clientes (${pct(t[1]/n)}).`])+tbl(sg_.map(q=>{const L=c.filter(x=>x.Segmento===q);return{q,n:L.length,i:avg(L,x=>x.Ingreso_Anual_COP),s:avg(L,x=>x.Score_Crediticio),d:dg(L),dp:sum(L,x=>DEP[x.ID_Cliente])}}).sort((x,y)=>y.n-x.n),[['Segmento',r=>r.q],['Clientes',r=>r.n,'n'],['Ingreso promedio',r=>money(r.i),'n'],['Score promedio',r=>nf(r.s),'n'],['Usan banca digital',r=>pct(r.d),'n'],['Depósitos',r=>money(r.dp),'n']])},
 can(){return ins([`<b>${pct(dg(c))}</b> de los clientes usa banca digital.`,`El canal preferido más común es <b>${top(grp(c,'Canal_Preferido'))[0]}</b>.`])+G(card('Canal preferido','',donut(grp(c,'Canal_Preferido')))+card('Uso de banca digital por segmento','',bars(sg_.map(q=>[q,dg(c.filter(x=>x.Segmento===q))]),pct)))},
 rie(){return ins([`Score promedio <b>${nf(avg(c,x=>x.Score_Crediticio))}</b> (rango 300 a 950).`,`${pct(c.filter(x=>x.Nivel_Riesgo==='Alto').length/n)} de los clientes está en riesgo alto.`])+G(card('Nivel de riesgo','',donut(grp(c,'Nivel_Riesgo')))+card('Score por segmento','Promedio',bars(sg_.map(q=>[q,avg(c.filter(x=>x.Segmento===q),x=>x.Score_Crediticio)]),nf)))},
 dep(){const t=top(grp(ct,'Tipo_Producto',x=>x.Saldo_COP));return ins([`Los clientes tienen <b>${money(sum(ct,x=>x.Saldo_COP))}</b> en ${nf(ct.length)} cuentas.`,`<b>${t[0]}</b> concentra el mayor saldo (${money(t[1])}).`])+G(card('Saldo por producto','',bars(grp(ct,'Tipo_Producto',x=>x.Saldo_COP),money))+card('Estado de las cuentas','',donut(grp(ct,'Estado'))))},
 sed(){return ins([S?`Estás viendo solo <b>${sede[S].Nombre_Sede}</b>.`:'Compara cuántos clientes y cuánto dinero tiene cada sede.'])+tbl(grp(c,'ID_Sede').map(([q,n_])=>{const L=c.filter(x=>x.ID_Sede===q);return{q,n:n_,ac:L.filter(x=>x.Estado==='Activo').length/n_,dp:sum(L,x=>DEP[x.ID_Cliente]),cr:sum(L,x=>CRE[x.ID_Cliente])}}).sort((x,y)=>y.n-x.n),[['Sede',r=>sede[r.q].Nombre_Sede],['Clientes',r=>r.n,'n'],['Activos',r=>pct(r.ac),'n'],['Depósitos',r=>money(r.dp),'n'],['Deuda',r=>money(r.cr),'n']])},
 ing(){const t=top(sg_.map(q=>[q,avg(c.filter(x=>x.Segmento===q),x=>x.Ingreso_Anual_COP)]));return ins([`Ingreso anual promedio por cliente: <b>${money(avg(c,x=>x.Ingreso_Anual_COP))}</b>.`,`El segmento con mayores ingresos es <b>${t[0]}</b> (${money(t[1])}).`])+card('Ingreso anual promedio por segmento','',bars(sg_.map(q=>[q,avg(c.filter(x=>x.Segmento===q),x=>x.Ingreso_Anual_COP)]),money))}};
 const dat={seg:'Tipos de clientes y su peso en el banco',can:'Cómo prefieren relacionarse con el banco',rie:'Qué tan confiable es cada cliente para prestarle',dep:'Dinero que los clientes guardan en el banco',sed:'Clientes y dinero en cada sede',ing:'Capacidad económica de los clientes'};
 const gt=gs(k).t,gr=sg_.map(q=>{const L=c.filter(x=>x.Segmento===q&&(!gt||CMO[x.ID_Cliente])).sort((x,y)=>(DEP[y.ID_Cliente]||0)-(DEP[x.ID_Cliente]||0));return{k:q,sub:L.length+' clientes',rows:L.map(x=>({...x,_id:x.ID_Cliente}))}}).sort((x,y)=>y.rows.length-x.rows.length);
 const cols=[['Cliente',x=>x.Nombre_Cliente+(x.Estado!=='Activo'?' <span class="tag bad">Inactivo</span>':'')],['Sede',x=>sede[x.ID_Sede].Ciudad],['Score',x=>x.Score_Crediticio,'n'],['Ingreso anual',x=>money(x.Ingreso_Anual_COP),'n'],['Depósitos',x=>money(DEP[x.ID_Cliente]||0),'n'],['Deuda',x=>money(CRE[x.ID_Cliente]||0),'n']];
 return K(kpi('Clientes',nf(c.length),'Activos '+pct(c.filter(x=>x.Estado==='Activo').length/n))+kpi('Usan banca digital',pct(dg(c)),'')+kpi('Score promedio',nf(avg(c,x=>x.Score_Crediticio)),'Rango 300 a 950')+kpi('Saldo en cuentas',money(sum(ct,x=>x.Saldo_COP)),nf(ct.length)+' cuentas'))
 +segB(k,VS)+ficha(k,VS,dat,V)+sh('Clientes por segmento',k,gt?'Mostrar todos':'Solo con mora >30 días')+acc(k,gr,cols,'cli')}},
cartera:{t:'Cartera y riesgo de crédito',d:'Elige un tema para ver su ficha, abre un producto para ver sus créditos y haz clic en un crédito para ver su ficha.',r(){
 const c=fl(D.Creditos,'ID_Sede'),SB=x=>x.Saldo_Capital_COP,tot=sum(c,SB)||1,m=c.filter(x=>x.Días_Mora>30),top=it=>it.slice().sort((x,y)=>y[1]-x[1])[0]||['-',0];
 const prods=grp(c,'Producto'),pr=L=>sum(L,x=>x.Provisión_COP);
 const VS=[['prod','Productos'],['cat','Categorías de riesgo'],['mora','Días de mora'],['sedes','Sedes'],['prov','Provisiones'],['gar','Garantías']];
 const V={
 prod(){const t=top(grp(c,'Producto',SB)),mt=top(prods.map(([k])=>[k,mora(c.filter(x=>x.Producto===k))]));
  return ins([`<b>${t[0]}</b> es el producto con más cartera: ${money(t[1])} (${pct(t[1]/tot)}).`,`<b>${mt[0]}</b> tiene la mora más alta: ${pct(mt[1])} de su saldo con más de 30 días.`])+tbl(prods.map(([k,n])=>{const L=c.filter(x=>x.Producto===k);return{k,n,s:sum(L,SB),t:avg(L,x=>x.Tasa_EA),mo:mora(L),pv:pr(L)}}).sort((x,y)=>y.s-x.s),[['Producto',r=>r.k],['Créditos',r=>r.n,'n'],['Cartera',r=>money(r.s),'n'],['% de la cartera',r=>pct(r.s/tot),'n'],['Tasa promedio',r=>pct(r.t),'n'],['Mora >30 días',r=>`<span class="tag ${r.mo>.08?'bad':'ok'}">${pct(r.mo)}</span>`,'n'],['Provisión',r=>money(r.pv),'n']])},
 cat(){const g=grp(c,'Categoría_Riesgo',SB).sort((x,y)=>x[0]<y[0]?-1:1),A=(g.find(x=>x[0][0]==='A')||[0,0])[1],DE=sum(g.filter(x=>'DE'.includes(x[0][0])),x=>x[1]);
  return ins([`${pct(A/tot)} de la cartera está en categoría <b>A</b> (al día o con mora menor a 30 días).`,`En categorías D y E hay ${money(DE)} (${pct(DE/tot)}): es la cartera con mayor riesgo de pérdida.`])+tbl(g.map(([k,v])=>{const L=c.filter(x=>x.Categoría_Riesgo===k);return{k,n:L.length,v,p:pr(L)}}),[['Categoría',r=>r.k],['Créditos',r=>r.n,'n'],['Saldo',r=>money(r.v),'n'],['% de la cartera',r=>pct(r.v/tot),'n'],['Provisión',r=>money(r.p),'n']])},
 mora(){const B=[['Al día',x=>x.Días_Mora===0],['1 a 30 días',x=>x.Días_Mora>0&&x.Días_Mora<=30],['31 a 60 días',x=>x.Días_Mora>30&&x.Días_Mora<=60],['61 a 90 días',x=>x.Días_Mora>60&&x.Días_Mora<=90],['91 a 180 días',x=>x.Días_Mora>90&&x.Días_Mora<=180],['Más de 180 días',x=>x.Días_Mora>180]].map(([k,f])=>{const L=c.filter(f);return{k,n:L.length,v:sum(L,SB)}});
  return ins([`<b>${c.filter(x=>x.Días_Mora>0).length}</b> de ${c.length} créditos tienen algún atraso; ${m.length} superan 30 días.`,`Con más de 90 días de atraso hay ${money(sum(c.filter(x=>x.Días_Mora>90),SB))} (${pct(sum(c.filter(x=>x.Días_Mora>90),SB)/tot)} de la cartera).`])+G(card('Saldo por tramo de mora','',bars(B.map(r=>[r.k,r.v]),money))+card('Mora por producto','% del saldo con más de 30 días',bars(prods.map(([k])=>[k,mora(c.filter(x=>x.Producto===k))]),pct)))},
 sedes(){const g=grp(c,'ID_Sede'),mt=top(g.map(([k])=>[k,mora(c.filter(x=>x.ID_Sede===k))]));
  return ins([S?`Estás viendo solo <b>${sede[S].Nombre_Sede}</b>. Quita el filtro para comparar sedes.`:`<b>${sede[mt[0]].Nombre_Sede}</b> tiene la mora más alta: ${pct(mt[1])} de su saldo.`])+tbl(g.map(([k,n])=>{const L=c.filter(x=>x.ID_Sede===k);return{k,n,s:sum(L,SB),mo:mora(L),pv:pr(L)}}).sort((x,y)=>y.s-x.s),[['Sede',r=>sede[r.k].Nombre_Sede],['Créditos',r=>r.n,'n'],['Cartera',r=>money(r.s),'n'],['Mora >30 días',r=>`<span class="tag ${r.mo>.08?'bad':'ok'}">${pct(r.mo)}</span>`,'n'],['Provisión',r=>money(r.pv),'n']])},
 prov(){const P_=pr(c),mv=sum(m,SB);
  return ins([`El banco ha provisionado <b>${money(P_)}</b>, un ${pct(P_/tot)} de la cartera.`,`Los créditos con más de 30 días de mora suman ${money(mv)}; la provisión cubre ${pct(P_/(mv||1))} de ese saldo.`])+G(card('Provisión por producto','Quién consume más provisión',donut(grp(c,'Producto',x=>x.Provisión_COP),money)))},
 gar(){const g=c.filter(x=>x.Con_Garantía_Real==='Sí'),n=c.filter(x=>x.Con_Garantía_Real!=='Sí');
  return ins([`${pct(sum(g,SB)/tot)} de la cartera tiene garantía real (vivienda o vehículo).`,`Mora con garantía: ${pct(mora(g))}. Mora sin garantía: ${pct(mora(n))}.`])+donut([['Con garantía real',sum(g,SB)],['Sin garantía',sum(n,SB)]],money)}};
 const dat={prod:'Cuánto se ha prestado en cada producto y cómo se comporta',cat:'Cartera clasificada según los días de atraso',mora:'Qué tan atrasada está la cartera',sedes:'Cartera y mora en cada sede',prov:'Dinero reservado para cubrir posibles pérdidas',gar:'Cartera respaldada por vivienda o vehículo'};
 const lst=prods.sort((x,y)=>y[1]-x[1]).map(([k,n])=>{const all=c.filter(x=>x.Producto===k),base=(CR?all.filter(x=>x.Días_Mora>30):all).sort((x,y)=>y.Días_Mora-x.Días_Mora||SB(y)-SB(x)),op=CA===k;
  return`<div class="ac ${op?'op':''}"><button class=ah onclick="setCA('${k}')"><b>${k}</b><span>${n} créditos · ${money(sum(all,SB))} · mora ${pct(mora(all))}</span></button>`+(op?(base.length?tbl(base.map(x=>({...x,_c:'cl',_o:`cr('${x.ID_Crédito}')`})),[['Crédito',x=>x.ID_Crédito],['Cliente',x=>CN[x.ID_Cliente]],['Saldo',x=>money(SB(x)),'n'],['Tasa',x=>pct(x.Tasa_EA),'n'],['Días mora',x=>`<span class="tag ${x.Días_Mora>90?'bad':x.Días_Mora>30?'':'ok'}">${x.Días_Mora}</span>`,'n'],['Categoría',x=>x.Categoría_Riesgo]],200):'<p class=h style="padding:12px 14px">No hay créditos con más de 30 días de mora en este producto.</p>'):'')+'</div>'}).join('');
 return K(kpi('Cartera total',money(tot),nf(c.length)+' créditos')+kpi('Mora >30 días',pct(mora(c)),money(sum(m,SB)))+kpi('Provisiones',money(pr(c)),pct(pr(c)/tot)+' de la cartera')+kpi('Tasa promedio',pct(avg(c,x=>x.Tasa_EA)),'Efectiva anual'))
 +`<div class=seg>${VS.map(([k,l])=>`<button class="${CV===k?'on':''}" onclick="setC('${k}')">${l}</button>`).join('')}</div>`
 +card(VS.find(x=>x[0]===CV)[1],dat[CV],V[CV](),'fi')
 +`<div class=sh><h3>Créditos por producto</h3><button class=tg onclick="togM()">${CR?'Mostrar todos':'Solo con mora >30 días'}</button></div><div class=al>${lst}</div>`}},
finanzas:{t:'Finanzas',d:'Elige un tema para ver su ficha, y abre un mes o una sede para ver su estado de resultados.',r(){
 const k='finanzas',f=fl(D.Finanzas_Mensual,'ID_Sede'),ing=sum(f,ING),ut=sum(f,r=>r.Utilidad_Neta_COP),ga=sum(f,GAS),top=it=>it.slice().sort((x,y)=>y[1]-x[1])[0]||['-',0];
 const um=MES.map((m,i)=>[i,sum(f.filter(r=>r.Mes.startsWith(m)),r=>r.Utilidad_Neta_COP)]),GS=[['Intereses de depósitos',sum(f,r=>r.Gasto_Intereses_Depósitos_COP)],['Nómina',sum(f,r=>r.Gasto_Nómina_COP)],['Provisiones',sum(f,r=>r.Provisiones_COP)],['Tecnología',sum(f,r=>r.Gastos_Tecnología_COP)],['Operativos',sum(f,r=>r.Gastos_Operativos_COP)],['Impuestos',sum(f,r=>r.Impuestos_COP)]];
 const VS=[['ing','Ingresos'],['gas','Gastos'],['uti','Utilidad'],['efi','Eficiencia'],['sed','Sedes'],['evo','Evolución']],sf=D.Sedes.map(x=>({s:x,f:D.Finanzas_Mensual.filter(r=>r.ID_Sede===x.ID_Sede)}));
 const V={ing(){return ins([`Ingresos anuales de <b>${money(ing)}</b>; ${pct(sum(f,r=>r.Ingresos_Intereses_COP)/(ing||1))} viene de intereses y ${pct(sum(f,r=>r.Ingresos_Comisiones_COP)/(ing||1))} de comisiones.`])+G(card('De dónde vienen','',donut([['Intereses',sum(f,r=>r.Ingresos_Intereses_COP)],['Comisiones',sum(f,r=>r.Ingresos_Comisiones_COP)],['Otros',sum(f,r=>r.Otros_Ingresos_COP)]],money))+card('Ingresos por sede','',bars(sf.map(x=>[x.s.Ciudad,sum(x.f,ING)]),money)))},
 gas(){const t=top(GS);return ins([`Gastos anuales de <b>${money(ga)}</b>. El mayor rubro es <b>${t[0]}</b> (${pct(t[1]/(ga||1))}).`,`La nómina representa ${pct(GS[1][1]/(ga||1))} de los gastos.`])+card('En qué se gasta','',bars(GS,money))},
 uti(){const mj=um.slice().sort((x,y)=>y[1]-x[1]);return ins([`Utilidad neta de <b>${money(ut)}</b>: queda ${pct(ut/(ing||1))} de cada peso que ingresa.`,`Mejor mes: <b>${MF[mj[0][0]]}</b> (${money(mj[0][1])}). Peor mes: <b>${MF[mj[mj.length-1][0]]}</b> (${money(mj[mj.length-1][1])}).`])+line(ML,[{n:'Utilidad neta',v:um.map(x=>x[1])}])},
 efi(){return ins([`Eficiencia de <b>${pct(EFI(f))}</b>: es la parte de los ingresos que se va en nómina, tecnología y operación. Menor es mejor.`])+card('Eficiencia por sede','Ordenadas de mayor a menor gasto relativo',bars(sf.map(x=>[x.s.Ciudad,EFI(x.f)]),pct))},
 sed(){return ins(['Compara el resultado anual de cada sede. Abre una sede abajo para ver su detalle.'])+tbl(sf.map(x=>({c:x.s.Nombre_Sede,i:sum(x.f,ING),g:sum(x.f,GAS),u:sum(x.f,r=>r.Utilidad_Neta_COP),e:EFI(x.f)})).sort((x,y)=>y.u-x.u),[['Sede',r=>r.c],['Ingresos',r=>money(r.i),'n'],['Gastos',r=>money(r.g),'n'],['Utilidad',r=>money(r.u),'n'],['Margen',r=>pct(r.u/(r.i||1)),'n'],['Eficiencia',r=>pct(r.e),'n']])},
 evo(){const a0=sum(f.filter(r=>r.Mes.startsWith(MES[0])),ING),a1=sum(f.filter(r=>r.Mes.startsWith(MES[11])),ING);return ins([`Los ingresos pasaron de ${money(a0)} en enero a ${money(a1)} en diciembre (${sg(vr(a1,a0))}).`])+line(ML,[{n:'Ingresos',v:mser(f,'Mes',ING)},{n:'Gastos',v:mser(f,'Mes',GAS)}])}};
 const dat={ing:'De dónde viene el dinero que ingresa',gas:'En qué se va el dinero',uti:'Lo que queda después de todos los gastos',efi:'Cuánto cuesta operar por cada peso de ingreso',sed:'Resultados de cada sede',evo:'Cómo cambió el año mes a mes'};
 return K(kpi('Ingresos anuales',money(ing),'Intereses '+pct(sum(f,r=>r.Ingresos_Intereses_COP)/(ing||1)))+kpi('Margen financiero',money(sum(f,r=>r.Margen_Financiero_COP)),'')+kpi('Utilidad neta',money(ut),'Margen '+pct(ut/(ing||1)))+kpi('Eficiencia',pct(EFI(f)),'Menor es mejor'))
 +segB(k,VS)+ficha(k,VS,dat,V)+card('Utilidad neta por mes','Cada barra es un mes. Haz clic en una barra para ver su estado de resultados.',vbars(MES.map((m,i)=>({v:um[i][1],name:ML[i],title:MF[i][0].toUpperCase()+MF[i].slice(1),fn:`fmes(${i})`}))),'fi')+card('Utilidad neta por sede','La altura es la utilidad del año. Haz clic en una barra para ver la ficha de la sede'+(S?' (en naranja, la sede filtrada).':'.'),vbars(sf.map(x=>({v:sum(x.f,r=>r.Utilidad_Neta_COP),name:x.s.Ciudad,title:x.s.Nombre_Sede,fn:`fsf('${x.s.ID_Sede}')`,sel:S===x.s.ID_Sede})).sort((p,q)=>q.v-p.v),true))}},
operaciones:{t:'Transacciones e incidentes',d:'Elige un tema para ver su ficha, abre un grupo y haz clic en un incidente o una transacción para ver su ficha.',r(){
 const k='operaciones',t=fl(D.Transacciones,'ID_Sede'),i=fl(D.Riesgo_Cumplimiento,'ID_Sede'),fr=t.filter(x=>x.Marca_Fraude_Sospechoso==1),n=t.length||1,top=it=>it.slice().sort((x,y)=>y[1]-x[1])[0]||['-',0],tm=MES.map(m=>t.filter(x=>x.Fecha.startsWith(m)).length);
 const VS=[['can','Canales'],['tip','Tipos'],['tre','Tendencia'],['fra','Fraude y rechazos'],['inc','Incidentes'],['per','Pérdidas']];
 const V={can(){const tc=top(grp(t,'Canal'));return ins([`<b>${tc[0]}</b> es el canal más usado: ${pct(tc[1]/n)} de las transacciones.`,`Entre App Móvil, Web y PSE se concentra ${pct(t.filter(x=>['App Móvil','Web','PSE'].includes(x.Canal)).length/n)} del uso.`])+G(card('Transacciones por canal','',donut(grp(t,'Canal')))+card('Dinero movido por canal','',bars(grp(t,'Canal',x=>x.Monto_COP),money)))},
 tip(){return ins([`Se movieron <b>${money(sum(t,x=>x.Monto_COP))}</b> en ${nf(t.length)} transacciones.`,`El tipo más frecuente es <b>${top(grp(t,'Tipo'))[0]}</b>.`])+G(card('Cantidad por tipo','',bars(grp(t,'Tipo')))+card('Dinero por tipo','',bars(grp(t,'Tipo',x=>x.Monto_COP),money)))},
 tre(){const mx=tm.indexOf(Math.max(...tm));return ins([`El mes con más movimiento fue <b>${MF[mx]}</b> (${tm[mx]} transacciones).`])+line(ML,[{n:'Transacciones',v:tm}],nf)},
 fra(){return ins([`<b>${fr.length}</b> transacciones están marcadas como sospechosas, por ${money(sum(fr,x=>x.Monto_COP))}.`,`${pct(t.filter(x=>x.Estado==='Rechazada').length/n)} fue rechazada y ${pct(t.filter(x=>x.Estado==='En revisión').length/n)} está en revisión. Abre el grupo de sospechosas abajo.`])+G(card('Estado de las transacciones','',donut(grp(t,'Estado')))+card('Sospechosas por canal','',bars(grp(fr,'Canal'))))},
 inc(){return ins([`<b>${i.length}</b> incidentes; ${i.filter(x=>x.Estado!=='Cerrado').length} siguen abiertos y ${i.filter(x=>x.Severidad==='Crítico').length} son críticos.`])+G(card('Por tipo','',bars(grp(i,'Tipo_Evento')))+card('Severidad','',donut(grp(i,'Severidad')))+card('Estado','',donut(grp(i,'Estado'))))},
 per(){const tp=top(grp(i,'Tipo_Evento',x=>x.Pérdida_Estimada_COP));return ins([`Pérdida estimada total: <b>${money(sum(i,x=>x.Pérdida_Estimada_COP))}</b>.`,`<b>${tp[0]}</b> es el evento más costoso (${money(tp[1])}).`])+G(card('Pérdida por tipo','',bars(grp(i,'Tipo_Evento',x=>x.Pérdida_Estimada_COP),money))+card('Pérdida por sede','',bars(grp(i,'ID_Sede',x=>x.Pérdida_Estimada_COP).map(([q,v])=>[sede[q].Ciudad,v]),money)))}};
 const dat={can:'Por dónde operan los clientes',tip:'Qué hacen los clientes con su dinero',tre:'Cómo cambió la actividad durante el año',fra:'Operaciones que requieren revisión',inc:'Eventos de riesgo y cumplimiento',per:'Cuánto han costado los incidentes'};
 const ga=gs(k).t,ic=['Fraude Externo','Fraude Interno','Falla Tecnológica','Alerta SARLAFT','Error Operativo','Ciberataque / Phishing','Reclamo Regulatorio','Incumplimiento Normativo'],
 gr=ic.map(q=>{const L=i.filter(x=>x.Tipo_Evento===q&&(!ga||x.Estado!=='Cerrado')).sort((x,y)=>y.Pérdida_Estimada_COP-x.Pérdida_Estimada_COP);return{k:q,sub:L.length+' incidentes · '+money(sum(L,x=>x.Pérdida_Estimada_COP)),rows:L.map(x=>({...x,_id:x.ID_Incidente}))}}).filter(g=>g.rows.length||!ga).concat([{k:'Transacciones sospechosas de fraude',sub:fr.length+' transacciones',fn:'ftx',cols:[['Transacción',x=>x.ID_Transacción],['Fecha',x=>x.Fecha],['Tipo',x=>x.Tipo],['Canal',x=>x.Canal],['Monto',x=>money(x.Monto_COP),'n'],['Estado',x=>x.Estado]],rows:fr.sort((x,y)=>y.Monto_COP-x.Monto_COP).map(x=>({...x,_id:x.ID_Transacción}))}]);
 const cols=[['Incidente',x=>x.ID_Incidente],['Fecha',x=>x.Fecha],['Sede',x=>sede[x.ID_Sede].Ciudad],['Severidad',x=>`<span class="tag ${x.Severidad==='Crítico'||x.Severidad==='Alto'?'bad':''}">${x.Severidad}</span>`],['Estado',x=>x.Estado],['Pérdida',x=>money(x.Pérdida_Estimada_COP),'n']];
 return K(kpi('Transacciones',nf(t.length),money(sum(t,x=>x.Monto_COP))+' movidos')+kpi('Rechazadas',pct(t.filter(x=>x.Estado==='Rechazada').length/n),'')+kpi('Sospechosas',nf(fr.length),money(sum(fr,x=>x.Monto_COP)))+kpi('Incidentes abiertos',nf(i.filter(x=>x.Estado!=='Cerrado').length),'De '+nf(i.length)+' registrados'))
 +segB(k,VS)+ficha(k,VS,dat,V)+sh('Incidentes y alertas',k,ga?'Mostrar todos':'Solo incidentes abiertos')+acc(k,gr,cols,'inc')}},
datos:{t:'Datos de origen',d:'Explora las tablas del Excel tal como están. Elige una hoja y busca por texto.',r(){
 const names=Object.keys(D);return`<div class=bar><select id=hs>${names.map(n=>`<option ${n===DS?'selected':''}>${n}</option>`).join('')}</select><input id=hq placeholder="Buscar..." value="${DQ}"></div><div id=ht></div>`},a(){
 $('#hs').onchange=e=>{DS=e.target.value;DQ='';TABS.datos.go()};$('#hq').oninput=e=>{DQ=e.target.value;TABS.datos.go(1)};TABS.datos.go()},go(k){
 const rows=D[DS],q=DQ.toLowerCase(),f=q?rows.filter(r=>Object.values(r).some(v=>String(v).toLowerCase().includes(q))):rows,h=Object.keys(rows[0]);
 $('#ht').innerHTML=`<p class=h>${nf(f.length)} de ${nf(rows.length)} filas (se muestran las primeras 150)</p>`+tbl(f,h.map(c=>[c.replace(/_/g,' '),r=>r[c]==null?'':typeof r[c]==='number'?(Math.abs(r[c])>=1000?nf(r[c]):r[c]):r[c],typeof rows[0][c]==='number'?'n':'']),150);if(k)$('#hq').focus()}}
};
let DS='Empleados',DQ='';
function setS(v){S=v;$('#sd').value=v;draw()}
function show(t){T=t;draw()}
function draw(){const x=TABS[T];document.querySelectorAll('nav button').forEach(b=>b.classList.toggle('on',b.dataset.t===T));$('#tt').textContent=x.t;$('#ds').textContent=x.d+(S&&T!=='datos'?' · Filtrado: '+sede[S].Nombre_Sede:'');$('#c').innerHTML=x.r();if(x.a)x.a()}
$('#nv').innerHTML=Object.entries(TABS).map(([k,v])=>`<button data-t=${k} onclick="show('${k}')">${v.t}</button>`).join('');
$('#sd').innerHTML='<option value="">Todas las sedes</option>'+D.Sedes.map(s=>`<option value=${s.ID_Sede}>${s.Nombre_Sede}</option>`).join('');
$('#sd').onchange=e=>{S=e.target.value;draw()};draw();
</script></body></html>
'''

import sys, json, datetime as dt
from openpyxl import load_workbook
src = sys.argv[1] if len(sys.argv) > 1 else "Banco_Andino_Datos_Analisis_IA.xlsx"
out = sys.argv[2] if len(sys.argv) > 2 else "dashboard.html"
wb = load_workbook(src, data_only=True)
data = {}
for ws in wb.worksheets:
    if ws.title == "Resumen":
        continue
    hs = []
    for c in ws[1]:
        if c.value is None:
            break
        hs.append(str(c.value))
    rows = []
    for r in ws.iter_rows(min_row=2, max_col=len(hs), values_only=True):
        if r[0] is None:
            continue
        rows.append({h: (v.date().isoformat() if isinstance(v, dt.datetime) else v) for h, v in zip(hs, r)})
    data[ws.title] = rows
js = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
open(out, "w", encoding="utf-8").write(TEMPLATE.replace("__DATA__", js))
print("Generado", out, "-", sum(len(v) for v in data.values()), "filas")
