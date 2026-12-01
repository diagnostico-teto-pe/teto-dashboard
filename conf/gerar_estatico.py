"""
Gera index.html (dashboard estático) a partir da planilha da Matriz de Expansão.
Uso:  python gerar_estatico.py [planilha.xlsx] [--chave SUA_CHAVE_GOOGLE_MAPS]
Sem --chave o mapa usa OpenStreetMap; com a chave, usa o Google Maps.
Requer: pip install pandas openpyxl
Não embute telefone nem nome de representante (a página pode ficar pública).
"""
import argparse, base64, json, re, unicodedata
from pathlib import Path
from datetime import date, datetime
import pandas as pd

ap = argparse.ArgumentParser()
ap.add_argument("planilha", nargs="?", default="MATRIZ_EXPANSAO_PRONTA_LOOKER.xlsx")
ap.add_argument("--chave", default="")
a = ap.parse_args()
NI = "Não informado"

MODELO = r"""<!doctype html>
<html lang="pt-BR" translate="no"><head><meta charset="utf-8"><meta name="google" content="notranslate">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>Dashboard Comunidades – TETO em Pernambuco</title><meta name="theme-color" content="#0092DD">
<link rel="icon" type="image/png" href="./logo-teto.png"><link rel="shortcut icon" type="image/png" href="./logo-teto.png"><link rel="apple-touch-icon" href="./logo-teto.png">
<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Montserrat:wght@500;600;700&family=Roboto:wght@300;400;500;700&display=swap" rel="stylesheet">
<script src="https://cdn.plot.ly/plotly-2.35.2.min.js"></script>
<style>
:root{--bg:#E6F3F3;--fg:#333333;--card:#FFFFFF;--bd:#CCE0E3;--ac:#0092DD;--mut:#868686}
@media(prefers-color-scheme:dark){:root{--bg:#14202a;--fg:#e8eef2;--card:#1d2b36;--bd:#2c3e4b;--ac:#3DB4F0;--mut:#9fb0bb}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:15px/1.45 Roboto,"Segoe UI",Arial,sans-serif}
h1,.c b,th,nav button{font-family:Montserrat,"Segoe UI",Arial,sans-serif}
header{display:grid;grid-template-columns:84px minmax(0,1fr) 84px;align-items:center;gap:18px;background:var(--card);border-bottom:5px solid #0092DD;padding:14px 5vw;text-align:center}
header:after{content:""}.logo{height:84px;width:84px;display:block}header h1{margin:0;font-size:1.35rem;font-weight:700;text-transform:uppercase;letter-spacing:.02em;color:var(--ac)}
header small{color:var(--mut)}main{max-width:1400px;margin:auto;padding:16px 5vw}#f{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:6px}
select,button{font:inherit;padding:7px 12px;background:var(--card);color:var(--fg);border:1px solid var(--bd);border-radius:8px;cursor:pointer}
select:focus,button:focus-visible{outline:2px solid var(--ac)}
nav{display:flex;flex-wrap:wrap;gap:6px;margin:14px 0}nav button{border-radius:999px;font-weight:600;font-size:.9rem}
nav button.on{background:#0092DD;color:#fff;border-color:#0092DD}
.g{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;margin:12px 0}
.c,.p{background:var(--card);border:1px solid var(--bd);border-radius:12px;box-shadow:0 1px 3px #0001}.c{padding:12px 16px;border-left:5px solid #0092DD}
.c small{display:block;color:var(--mut)}.c b{font-size:1.8rem;color:var(--ac)}.p{padding:8px 10px}
.g2{display:grid;grid-template-columns:1fr 1fr;gap:14px}@media(max-width:850px){.g2{grid-template-columns:1fr}header{grid-template-columns:1fr;justify-items:center}header:after{display:none}}
.ch{height:360px}#gm,#om{height:600px;border-radius:12px;overflow:hidden}.t{overflow-x:auto}
table{border-collapse:collapse;width:100%}td,th{padding:7px 10px;border-bottom:1px solid var(--bd);text-align:left;font-size:.9rem}
th{position:sticky;top:0;background:var(--card);color:var(--ac);font-size:.8rem;text-transform:uppercase}tr:nth-child(even) td{background:#0092dd0d}a{color:var(--ac)}
.bd{display:inline-block;background:var(--card);border:1px solid var(--bd);border-radius:999px;padding:6px 14px;margin:8px 0;font-weight:500;color:var(--ac)}
small,footer{color:var(--mut)}footer{padding:8px 5vw 24px;font-size:.85rem}#det{margin:10px 0;min-height:24px}
</style></style></head><body>
<header>__LOGOHTML__<div><h1>Dashboard Comunidades</h1><small>TETO em Pernambuco · Dados e Diagnóstico · Mapeamento de comunidades</small></div></header><main>
<div id="f"></div><small id="nota"></small><div id="kpi" class="g"></div>
<nav><button data-t="viz" class="on">📊 Visão geral</button><button data-t="mapa">🗺️ Mapa</button><button data-t="tab">📋 Tabela</button><button data-t="pend">⚠️ Pendências</button></nav>
<section id="viz"><div class="g2"><div class="p"><select id="selmun"></select><div id="c1" class="ch"></div></div><div class="p"><div id="c2" class="ch"></div></div>
<div class="p"><div id="c3" class="ch"></div></div><div class="p"><select id="eixo"><option>Enquete por status</option><option>Visitas por ano</option><option>Completude dos dados</option></select><div id="c4" class="ch"></div></div></div></section>
<section id="mapa" style="display:none"><select id="por"><option value="status">Colorir por status</option><option value="cat">Colorir por categoria</option></select>
<div id="sem" class="bd"></div><div id="gm"></div><div id="om"></div><div id="leg"></div><div id="det">Clique em um ponto do mapa para ver os detalhes.</div></section>
<section id="tab" style="display:none"><div class="t" id="tb"></div></section>
<section id="pend" style="display:none"><small>Itens a corrigir na base (aba PENDENCIAS da planilha).</small><div class="t" id="pd"></div></section>
</main><footer>Dados atualizados em __GERADO__. Desenvolvido por <a href="https://www.linkedin.com/in/carolaraujodev/" target="_blank" rel="noopener noreferrer">Caroline Araujo</a>.</footer>
<script>
const D=__DATA__,P=__PEND__,KEY="__CHAVE__",NI="Não informado",$=i=>document.getElementById(i),
F=[["mun","Município"],["status","Status padronizado"],["cat","Categoria"],["lid","Liderança"],["mv","Origem MV"],["fund","Situação fundiária"],["risco","Risco ambiental"],["dem","Demanda construtiva"]],
sel={},COR={"Já trabalhamos":"#0092DD","Já visitamos":"#D78E01","Não visitamos":"#868686",[NI]:"#CCE0E3"},
PAL=["#0092DD","#D78E01","#EA6D4F","#231837","#868686","#CCE0E3","#C9E2C9","#333333"],CATS=[...new Set(D.map(d=>d.cat))].sort();
const cor=(d,p)=>p==="status"?COR[d.status]||"#868686":PAL[CATS.indexOf(d.cat)%PAL.length],vz=[];
let aba="viz",M,MK=[],IW,TOP,pronto=!KEY;
F.forEach(([k,t])=>{const o=[...new Set(D.map(d=>d[k]))].sort();if(o.length<2&&o[0]===NI){vz.push(t);return}
 const s=document.createElement("select");s.innerHTML=`<option value="">${t}: todos</option>`+o.map(v=>`<option>${v}</option>`).join("");
 s.onchange=()=>k==="mun"?setMun(s.value):(sel[k]=s.value,draw());if(k==="mun")TOP=s;$("f").append(s)});
if(vz.length)$("nota").textContent="Ainda sem dados na planilha: "+vz.join(", ")+".";
document.querySelectorAll("nav button").forEach(b=>b.onclick=()=>{aba=b.dataset.t;
 document.querySelectorAll("nav button").forEach(x=>x.classList.toggle("on",x===b));
 ["viz","mapa","tab","pend"].forEach(t=>$(t).style.display=t===aba?"block":"none");draw()});
$("eixo").onchange=$("por").onchange=()=>draw();
const cnt=(a,k)=>Object.entries(a.reduce((m,d)=>(m[d[k]]=(m[d[k]]||0)+1,m),{})),
info=d=>`<b>${d.nome}</b><br>${d.mun} · ${d.status}<br>Categoria: ${d.cat} · Liderança: ${d.lid}<br>Famílias: ${d.fam??"—"}<br>
<a target="_blank" href="https://www.google.com/maps?q=${d.lat},${d.lon}">Google Maps</a>`+(d.earth?` · <a target="_blank" href="${d.earth}">Google Earth</a>`:""),
tabela=(h,l)=>`<table><tr>${h.map(x=>`<th>${x}</th>`).join("")}</tr>${l.map(r=>`<tr>${r.map(x=>`<td>${x}</td>`).join("")}</tr>`).join("")}</table>`;
function setMun(v){sel.mun=v;$("selmun").value=v;if(TOP)TOP.value=v;draw()}
const nm=cnt(D.filter(d=>d.mun!==NI),"mun").sort((a,b)=>b[1]-a[1]);
$("selmun").innerHTML='<option value="">Todos os municípios</option>'+nm.map(([n,c])=>`<option value="${n}">${n} (${c})</option>`).join("");
$("selmun").onchange=e=>setMun(e.target.value);
if(KEY){window.gok=()=>{pronto=true;draw()};const s=document.createElement("script");
 s.src=`https://maps.googleapis.com/maps/api/js?key=${KEY}&callback=gok`;s.async=true;document.head.append(s)}
function draw(){
 const r=D.filter(d=>F.every(([k])=>!sel[k]||d[k]===sel[k])),id=r.filter(d=>d.idade!=null),
 iv=id.map(d=>d.idade).sort((a,b)=>a-b),mid=Math.floor(iv.length/2),
 med=iv.length?(iv.length%2?iv[mid]:((iv[mid-1]+iv[mid])/2)).toFixed(1):"—";
 $("kpi").innerHTML=[["Comunidades",r.length],["Famílias mapeadas",r.reduce((s,d)=>s+(d.fam||0),0).toLocaleString("pt-BR")],
 ["Com enquete aplicada",r.length?Math.round(100*r.filter(d=>d.enq).length/r.length)+"%":"—"],
 ["Idade mediana (anos)",med]].map(([t,v])=>`<div class="c"><small>${t}</small><b>${v}</b></div>`).join("");
 const L={paper_bgcolor:"rgba(0,0,0,0)",plot_bgcolor:"rgba(0,0,0,0)",font:{family:"Roboto,Arial,sans-serif",color:getComputedStyle(document.body).color},margin:{t:40,l:50,r:10,b:40}};
 if(aba==="viz"){
  const rm=D.filter(d=>F.every(([k])=>k==="mun"||!sel[k]||d[k]===sel[k])),m=cnt(rm,"mun").sort((a,b)=>b[1]-a[1]),C={responsive:true,displayModeBar:false},lay=(t,o)=>({...L,title:{text:t.toUpperCase(),x:0,font:{family:"Montserrat,Arial,sans-serif",size:12}},...o}),
  ST=["Já trabalhamos","Já visitamos","Não visitamos"],LD=["Sim","Não",NI],LC={Sim:"#0092DD",Não:"#EA6D4F",[NI]:"#CCE0E3"},s=cnt(r,"status"),ev=$("eixo").value;
  Plotly.react("c1",[{type:"bar",x:m.map(e=>e[0]),y:m.map(e=>e[1]),text:m.map(e=>e[1]),marker:{color:m.map(e=>!sel.mun||e[0]===sel.mun?"#0092DD":"#CCE0E3")}}],lay("Comunidades por município"+(sel.mun?` — ${sel.mun}: ${r.length}`:"")),C);
  if(!$("c1").dataset.on){$("c1").dataset.on=1;$("c1").on("plotly_click",e=>{const x=e.points[0].x;if(x!==NI)setMun(sel.mun===x?"":x)})}
  Plotly.react("c2",[{type:"pie",hole:.55,labels:s.map(x=>x[0]),values:s.map(x=>x[1]),marker:{colors:s.map(x=>COR[x[0]]||"#868686")}}],lay("Status padronizado"),C);
  Plotly.react("c3",LD.map(l=>({type:"bar",name:"Liderança: "+l,x:ST,y:ST.map(t=>r.filter(d=>d.status===t&&d.lid===l).length),marker:{color:LC[l]}})),
   lay("Liderança por status",{barmode:"stack",legend:{orientation:"h"}}),C);
  let tr,o={};
  if(ev==="Enquete por status"){tr=[["Sim",1,"#0092DD"],["Não",0,"#868686"]].map(([n,v,c])=>({type:"bar",name:"Enquete: "+n,x:ST,y:ST.map(t=>r.filter(d=>d.status===t&&d.enq===v).length),marker:{color:c}}));o={barmode:"stack",legend:{orientation:"h"}}}
  else if(ev==="Visitas por ano"){const e=cnt(r.filter(d=>d.visita),"visita").sort();tr=[{type:"bar",x:e.map(x=>x[0]),y:e.map(x=>x[1]),text:e.map(x=>x[1]),marker:{color:"#0092DD"}}];o={xaxis:{type:"category"}}}
  else{const f=[["Coordenadas",d=>d.lat!=null],["Nº de famílias",d=>d.fam!=null],["Ano de formação",d=>d.ano!=null],["Liderança informada",d=>d.lid!==NI],
    ["Situação fundiária",d=>d.fund!==NI],["Risco ambiental",d=>d.risco!==NI],["Demanda construtiva",d=>d.dem!==NI]].map(([n,g])=>[n,r.length?Math.round(100*r.filter(g).length/r.length):0]);
   tr=[{type:"bar",orientation:"h",y:f.map(x=>x[0]),x:f.map(x=>x[1]),text:f.map(x=>x[1]+"%"),marker:{color:f.map(x=>x[1]<30?"#EA6D4F":x[1]<70?"#D78E01":"#0092DD")}}];o={yaxis:{autorange:"reversed"},xaxis:{range:[0,100],ticksuffix:"%"}}}
  Plotly.react("c4",tr,lay(ev,o),C)}
 if(aba==="mapa"){
  const g=r.filter(d=>d.lat!=null),p=$("por").value,ks=[...new Set(g.map(d=>p==="status"?d.status:d.cat))];
  $("sem").textContent=`${sel.mun?sel.mun+": ":""}${r.length} comunidade${r.length===1?"":"s"} · ${g.length} no mapa`+(r.length>g.length?` · ${r.length-g.length} sem coordenadas`:"");
  $("leg").innerHTML=ks.map(k=>`<span style="color:${cor(g.find(d=>(p==="status"?d.status:d.cat)===k),p)}">●</span> ${k} &nbsp;`).join("");
  $("gm").style.display=KEY?"block":"none";$("om").style.display=KEY?"none":"block";
  if(KEY&&pronto&&window.google){
   if(!M){M=new google.maps.Map($("gm"),{center:{lat:-8.05,lng:-34.9},zoom:10});IW=new google.maps.InfoWindow()}
   MK.forEach(m=>m.setMap(null));MK=[];const b=new google.maps.LatLngBounds();
   g.forEach(d=>{const q={lat:d.lat,lng:d.lon};b.extend(q);const m=new google.maps.Marker({position:q,map:M,title:d.nome,
    icon:{path:google.maps.SymbolPath.CIRCLE,scale:Math.max(7,Math.min(16,Math.sqrt(d.fam||60)*.9)),fillColor:cor(d,p),fillOpacity:.85,strokeColor:"#fff",strokeWeight:1}});
    m.addListener("click",()=>{IW.setContent(info(d));IW.open(M,m)});MK.push(m)});
   if(g.length){M.fitBounds(b,40);google.maps.event.addListenerOnce(M,"idle",()=>{if(M.getZoom()>15)M.setZoom(15)})}}
  if(!KEY){
   let c={lat:-8.05,lon:-34.9},z=9;
   if(g.length){const la=g.map(d=>d.lat),lo=g.map(d=>d.lon),x=Math.max(Math.max(...la)-Math.min(...la),.01)*1.4,y=Math.max(Math.max(...lo)-Math.min(...lo),.01)*1.4;
    c={lat:(Math.max(...la)+Math.min(...la))/2,lon:(Math.max(...lo)+Math.min(...lo))/2};z=Math.min(Math.log2(560*360/(512*x)),Math.log2(($("om").clientWidth||900)*360/(512*y)),12.5)}
   Plotly.react("om",ks.map(k=>{const a=g.filter(d=>(p==="status"?d.status:d.cat)===k);return{type:"scattermapbox",mode:"markers",name:k,lat:a.map(d=>d.lat),lon:a.map(d=>d.lon),
    text:a.map(d=>`<b>${d.nome}</b><br>${d.mun}<br>Famílias: ${d.fam??"—"}`),hoverinfo:"text",customdata:a.map(d=>d.nome),
    marker:{size:a.map(d=>Math.max(10,Math.min(26,Math.sqrt(d.fam||60)*1.6))),color:cor(a[0],p)}}}),
    {...L,mapbox:{style:"open-street-map",center:c,zoom:z},margin:{t:0,l:0,r:0,b:0},height:560,legend:{orientation:"h"}},{responsive:true});
   if(!$("om").dataset.on){$("om").dataset.on=1;$("om").on("plotly_click",e=>{$("det").innerHTML=info(D.find(x=>x.nome===e.points[0].customdata))})}}}
 if(aba==="tab")$("tb").innerHTML=tabela(["Comunidade","Município","Status","Categoria","Liderança","Famílias","Enquete","Origem MV","Mapa"],
  r.map(d=>[d.nome,d.mun,d.status,d.cat,d.lid,d.fam??"—",d.enq?"Sim":"Não",d.mv,d.lat!=null?`<a target="_blank" href="https://www.google.com/maps?q=${d.lat},${d.lon}">abrir</a>`:"—"]));
 if(aba==="pend")$("pd").innerHTML=tabela(P.cols,P.rows);
}
draw();
</script></body></html>
"""


def vazio(v):
    return v is None or (not isinstance(v, str) and pd.isna(v)) or str(v).strip() in ("", "-")


def txt(v, pad=NI):
    return pad if vazio(v) else re.sub(r"\.0$", "", re.sub(r"\s+", " ", str(v)).strip())


def nz(v):
    try:
        return None if vazio(v) else float(v)
    except ValueError:
        return None


def chave(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().lower()


def coords(r):
    m = re.match(r"^\s*(-?\d+(?:[.,]\d+)?)\s*[,;]\s*(-?\d+(?:[.,]\d+)?)\s*$", str(r.get("COORDENADAS_MANUAL")))
    if m:
        return float(m[1].replace(",", ".")), float(m[2].replace(",", "."))
    la, lo = nz(r.get("LATITUDE_LINK")), nz(r.get("LONGITUDE_LINK"))
    if la is not None and lo is not None:
        return la, lo
    m = re.search(r"@(-?\d+\.\d+),(-?\d+\.\d+)", str(r.get("LINK_EARTH")))
    return (float(m[1]), float(m[2])) if m else (None, None)


df = pd.read_excel(a.planilha, sheet_name="BASE_LOOKER")
rows, vistos = [], set()
for _, r in df.iterrows():
    nome = txt(r.get("NOME_COMUNIDADE"), "")
    if not nome or chave(nome) in vistos:
        continue
    vistos.add(chave(nome))
    mv = txt(r.get("ORIGEM_MV"), "") or ("MV 2026" if r.get("Aba_Origem") == "MV2604" else "Fora do MV")
    cat = txt(r.get("CATEGORIA"))
    cat = "Revisar (valor 2026)" if re.fullmatch(r"\d{4}", cat) else cat
    ano, idade = nz(r.get("ANO_FORMACAO")), nz(r.get("IDADE_ANOS"))
    if idade is None and ano:
        idade = date.today().year - ano
    la, lo = coords(r)
    link = r.get("LINK_EARTH")
    rows.append(dict(
        nome=nome, mun=txt(r.get("MUNICIPIO")), status=txt(r.get("STATUS_PADRONIZADO"), "Não visitamos"), cat=cat,
        lid={"sim": "Sim", "nao": "Não"}.get(chave(r.get("LIDERANCA_PADRONIZADA")), NI), mv=mv,
        fund=txt(r.get("SITUACAO_FUNDIARIA")), risco=txt(r.get("RISCO_AMBIENTAL")), dem=txt(r.get("DEMANDA_CONSTRUTIVA")),
        visita=nz(r.get("ANO_VISITA")), fam=nz(r.get("N_FAMILIAS")), enq=int(nz(r.get("ENQUETE_FLAG")) or 0), ano=ano, idade=idade, lat=la, lon=lo,
        earth=link if isinstance(link, str) and link.startswith("http") else None))

try:
    pd_ = pd.read_excel(a.planilha, sheet_name="PENDENCIAS")
    pend = dict(cols=[str(c) for c in pd_.columns], rows=[[txt(v, "") for v in l] for l in pd_.itertuples(index=False)])
except Exception:
    pend = dict(cols=["Aviso"], rows=[["Aba PENDENCIAS não encontrada."]])

js = lambda o: json.dumps(o, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
lp = Path(__file__).parent / "logo-teto-web.jpg"
logo = (f'<img class="logo" alt="TETO | TECHO" src="data:image/jpeg;base64,{base64.b64encode(lp.read_bytes()).decode()}">'
        if lp.exists() else "")
if not logo:
    print("AVISO: logo-teto-web.jpg não encontrado ao lado do script; o cabeçalho ficará sem logo.")
html = (MODELO.replace("__LOGOHTML__", logo).replace("__DATA__", js(rows)).replace("__PEND__", js(pend)).replace("__CHAVE__", a.chave)
        .replace("__GERADO__", datetime.now().strftime("%d/%m/%Y")))
open("index.html", "w", encoding="utf-8").write(html)
print(f"index.html gerado: {len(rows)} comunidades, {sum(d['lat'] is not None for d in rows)} no mapa, "
      f"mapa {'Google' if a.chave else 'OpenStreetMap (sem --chave)'}")