/* Subida del stock desde el navegador. Lo usan index.html (botón "⬆️ Subir Excel") y subir.html.
   Lee el Excel en el navegador, arma la página nueva con la misma lógica que herramientas/build.js, ofertas.js y merc.js,
   la controla producto por producto contra el Excel (como verify.js) y sube SOLO index.html al repo. El Excel nunca se sube. */
(function(){
const OWNER="navarroachestock", REPO="Stock-NA-Outlet-Mawi", BRANCH="main", API=`https://api.github.com/repos/${OWNER}/${REPO}`;
const LS="na_stock_token";
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const fmt=(n,d=0)=>Number(n||0).toLocaleString("es-AR",{maximumFractionDigits:d,minimumFractionDigits:d});
const fmtP=n=>"$"+Number(n||0).toLocaleString("es-AR",{maximumFractionDigits:2});
const SL={};
let memTok="", memWho="";
SL.token=()=>{ try{ return localStorage.getItem(LS)||memTok; }catch(e){ return memTok; } };
SL.who=()=>{ try{ return localStorage.getItem(LS+"_who")||memWho; }catch(e){ return memWho; } };
SL.guardar=(t,w)=>{ memTok=t; memWho=w; try{ localStorage.setItem(LS,t); localStorage.setItem(LS+"_who",w); }catch(e){} };
SL.salir=()=>{ memTok=""; memWho=""; try{ localStorage.removeItem(LS); localStorage.removeItem(LS+"_who"); }catch(e){} };
function gh(path,opt={}){
  return fetch(API+path,{...opt,headers:{Authorization:"Bearer "+SL.token(),Accept:"application/vnd.github+json",...(opt.headers||{})}})
    .then(async r=>{ const j=await r.json().catch(()=>({})); if(!r.ok) throw new Error(`GitHub ${r.status}: ${j.message||""}`); return j; });
}
function b64dec(s){ const bin=atob(s.replace(/\n/g,"")); const u=new Uint8Array(bin.length); for(let i=0;i<bin.length;i++)u[i]=bin.charCodeAt(i); return new TextDecoder().decode(u); }
function b64enc(str){ const u=new TextEncoder().encode(str); let bin=""; for(let i=0;i<u.length;i+=0x8000) bin+=String.fromCharCode.apply(null,u.subarray(i,i+0x8000)); return btoa(bin); }
function loadXLSX(){ return new Promise((ok,ko)=>{ if(window.XLSX) return ok(window.XLSX); const s=document.createElement("script"); s.src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"; s.onload=()=>ok(window.XLSX); s.onerror=()=>ko(new Error("No se pudo cargar el lector de Excel. Revisá la conexión.")); document.head.appendChild(s); }); }
const fechaAR=ms=>new Date(ms).toLocaleDateString("es-AR",{timeZone:"America/Argentina/Buenos_Aires",day:"2-digit",month:"2-digit",year:"numeric"});

/* ---- Mercadería a recibir (misma lógica que herramientas/merc.js) ---- */
function leerMerc(XLSX,wb){
  const N=s=>String(s??'').normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase().trim();
  const sh=wb.SheetNames.find(n=>/mercader/i.test(n)); if(!sh) return null;
  const A=XLSX.utils.sheet_to_json(wb.Sheets[sh],{header:1,raw:true,defval:''});
  let hi=-1,c={};
  for(let i=0;i<Math.min(10,A.length);i++){const h=A[i].map(N);const f=re=>h.findIndex(x=>re.test(x));
    c={cod:f(/^cod|^ar_codig|articulo/),n:f(/descr/),m:f(/marca/),f:f(/entrega|fecha/),comp:f(/^comprado/),rec:f(/^recibido/),cpr:f(/comprometido/),rr:f(/recibiremos|a recibir/),nro:f(/numero|orden/)};
    if(c.n>=0&&c.rr>=0){hi=i;break;}}
  if(hi<0) throw new Error('No encontré los encabezados en la hoja de mercadería a recibir.');
  const num=v=>typeof v==='number'?v:(parseFloat(String(v).replace(/\./g,'').replace(',','.'))||0);
  const out=[];
  for(const r of A.slice(hi+1)){ const n=String(r[c.n]??'').trim(); if(!n) continue;
    let f=r[c.f]; f=(f instanceof Date && f.getFullYear()<2100)? f.toISOString().slice(0,10) : null;
    out.push([String(r[c.cod]??'').trim(), n.replace(/¥/g,'Ñ').replace(/\\/g,'Ñ').replace(/\s+/g,' '), String(r[c.m]??'').trim(), f, num(r[c.comp]), num(r[c.rec]), num(r[c.cpr]), num(r[c.rr]), String(r[c.nro]??'').trim()]);
  }
  return out;
}
/* ---- Ofertas (misma lógica que herramientas/ofertas.js) ---- */
function leerOfertas(XLSX,wb,rows){
  const sh=wb.SheetNames.find(n=>/ofert/i.test(n)); if(!sh) return null;
  const N=s=>String(s??'').normalize('NFD').replace(/[̀-ͯ]/g,'').toUpperCase().replace(/¥|\\/g,'N').replace(/[^A-Z0-9]+/g,' ').trim();
  const num=v=>{if(v==null||v==='')return null;if(typeof v==='number')return v;let s=String(v).replace(/[^\d,.\-]/g,'');if(s.includes(','))s=s.replace(/\./g,'').replace(',','.');else if((s.match(/\./g)||[]).length>1||/^\d{1,3}\.\d{3}$/.test(s))s=s.replace(/\./g,'');const n=parseFloat(s);return isFinite(n)?n:null;};
  const A=XLSX.utils.sheet_to_json(wb.Sheets[sh],{header:1,raw:true,defval:''});
  let hi=-1,c={};
  for(let i=0;i<Math.min(20,A.length);i++){const h=A[i].map(x=>N(x).toLowerCase());
    const f=(re,not=[])=>h.findIndex((x,j)=>re.test(x)&&!not.includes(j));
    c.n=f(/descr/); if(c.n<0) c.n=f(/producto|nombre/);
    c.cod=f(/^cod|codigo|sku|^articulo$|^art$/,[c.n]);
    c.pct=f(/descuento|porc|dto|^%|off/,[c.n]);
    c.po=f(/preoferta|precio oferta|oferta|promo/,[c.n,c.pct]);
    c.pl=f(/precionac|lista|precio$/,[c.n,c.po]);
    c.fin=f(/finaliza|vence|hasta|vigencia/);
    if((c.n>=0||c.cod>=0)&&(c.pct>=0||c.po>=0)){hi=i;break;}}
  if(hi<0) throw new Error('No encontré los encabezados en la hoja de ofertas.');
  const prods=new Map();for(const r of rows) if(!prods.has(r[1])) prods.set(r[1],{nombre:r[0],pm:r[6]});
  const byName=new Map();for(const [code,p] of prods){const k=N(p.nombre);(byName.get(k)||byName.set(k,[]).get(k)).push(code);}
  const out={},sinMatch=[],avisos=[];let total=0;
  for(const r of A.slice(hi+1)){
    const name=String(r[c.n]??'').replace(/ /g,' ').trim(), cod=c.cod>=0?String(r[c.cod]??'').trim():'';
    if(!name&&!cod) continue; total++;
    let pct=c.pct>=0?num(r[c.pct]):null, po=c.po>=0?num(r[c.po]):null, pl=c.pl>=0?num(r[c.pl]):null;
    if(pct!=null&&pct>0&&pct<1) pct=pct*100;
    let codes=[];
    if(cod&&prods.has(cod)) codes=[cod]; else if(!cod){ codes=byName.get(N(name))||[]; }
    if(!codes.length){sinMatch.push(`${cod} ${name}`);continue;}
    let fin=c.fin>=0?r[c.fin]:null; if(fin instanceof Date){ fin = fin.getFullYear()<2100 ? fin.toISOString().slice(0,10) : null; } else fin=null;
    for(const code of codes){ const pm=prods.get(code).pm;
      if(pl!=null&&pm&&Math.abs(pl-pm)>0.01) avisos.push(`${name}: precio de lista en ofertas ${fmtP(pl)} y en stock ${fmtP(pm)}`);
      if(po==null&&pct!=null) po=Math.round((pl||pm)*(1-pct/100)*100)/100;
      if(pct==null&&po!=null&&(pl||pm)) pct=Math.round((1-po/(pl||pm))*1000)/10;
      const chk=(pl||pm)?Math.round((pl||pm)*(1-pct/100)*100)/100:null;
      if(chk!=null&&Math.abs(chk-po)>1) avisos.push(`${name}: oferta ${fmtP(po)} no coincide con ${pct}% (daría ${fmtP(chk)})`);
      out[code]={po,pct,fin}; }
  }
  return {out,total,sinMatch,avisos};
}
/* ---- Novedades (igual que build.js; si ya se subió otro Excel hoy, se suma a las novedades de hoy) ---- */
function novedades(prev,rows){
  const P=new Map(),Q=new Map();
  for(const r of prev.rows||[]) if(!P.has(r[1])) P.set(r[1],r);
  for(const r of rows) if(!Q.has(r[1])) Q.set(r[1],r);
  const hoy=fechaAR(Date.now()), mismoDia = prev.updatedAt && fechaAR(prev.updatedAt)===hoy && prev.nov;
  if(!mismoDia){
    const nov={desde:prev.updatedAt?fechaAR(prev.updatedAt):'',nuevos:[],agotados:[],precios:[]};
    for(const [c] of Q) if(!P.has(c)) nov.nuevos.push(c);
    for(const [c,r] of P) if(!Q.has(c)) nov.agotados.push({c,n:r[0]});
    for(const [c,r] of Q){ const o=P.get(c); if(o&&o[6]&&r[6]&&Math.abs(o[6]-r[6])>0.001) nov.precios.push({c,n:r[0],a:o[6],b:r[6]}); }
    return nov;
  }
  // Segunda subida del mismo día: comparar contra el stock del día anterior (base de las novedades ya publicadas)
  const pn=prev.nov, prevNuevos=new Set(pn.nuevos), prevAgot=new Map(pn.agotados.map(a=>[a.c,a])), basePrecio=new Map(pn.precios.map(p=>[p.c,p.a]));
  const nov={desde:pn.desde,nuevos:[],agotados:[],precios:[]};
  for(const [c] of Q){ if(prevNuevos.has(c) || (!P.has(c) && !prevAgot.has(c))) nov.nuevos.push(c); }
  for(const [c,a] of prevAgot) if(!Q.has(c)) nov.agotados.push(a);
  for(const [c,r] of P) if(!Q.has(c) && !prevNuevos.has(c) && !prevAgot.has(c)) nov.agotados.push({c,n:r[0]});
  for(const [c,r] of Q){ if(prevNuevos.has(c)) continue; const base = basePrecio.has(c) ? basePrecio.get(c) : (P.has(c)?P.get(c)[6]:null);
    if(base&&r[6]&&Math.abs(base-r[6])>0.001) nov.precios.push({c,n:r[0],a:base,b:r[6]}); }
  return nov;
}

/* ---- Control final: abre la página nueva (sin publicarla) y compara producto por producto contra el Excel crudo (igual que verify.js) ---- */
function leerCrudo(XLSX,wb){
  const sh=wb.SheetNames.find(n=>{const h=(XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,raw:true})[0]||[]).map(String);return h.includes('ar_codig')&&h.includes('ubicacion')&&h.includes('disponible');});
  if(!sh) throw new Error("No encontré la hoja de stock con las columnas de siempre (ar_codig, ubicacion, disponible, metros, precio). No publiqué nada: mandale el Excel a Claude para revisarlo.");
  const A=XLSX.utils.sheet_to_json(wb.Sheets[sh],{header:1,raw:true});const H=A[0].map(String);const ix=k=>H.indexOf(k);
  const exp={},price={};
  for(const r of A.slice(1)){ if(!r[ix('ar_descr')]) continue;
    const u=String(r[ix('ubicacion')]).replace(/\W/g,'').toUpperCase();
    const loc=u.includes('MEGA')?'Dep Mega':u.startsWith('DEP')?'Depósito Mashwitz':'Mi local (Mashwitz)';
    const c=String(r[ix('ar_codig')]).trim(), k=c+'|'+loc, e=exp[k]||(exp[k]={m2:0,c:0});
    e.m2+=+r[ix('metros')]||0; e.c+=+r[ix('disponible')]||0; price[c]=+r[ix('precio')]||0; }
  return {exp,price};
}
function verificar(XLSX,wb,out,emb){
  return new Promise((ok,ko)=>{
    const {exp,price}=leerCrudo(XLSX,wb);
    const fr=document.createElement('iframe'); fr.style.cssText='position:absolute;width:390px;height:800px;left:-9999px;top:0'; fr.setAttribute('sandbox','allow-scripts allow-same-origin');
    let hecho=false; const fin=(f,v)=>{ if(hecho) return; hecho=true; clearTimeout(to); fr.remove(); f(v); };
    const to=setTimeout(()=>fin(ko,new Error("La página nueva no terminó de cargar para controlarla. No publiqué nada.")),20000);
    fr.onload=()=>setTimeout(()=>{ try{
      const w=fr.contentWindow;
      const got=w.eval('products.map(x=>({c:x.codigo,pm:x.pm,pc:x.pc,mc:x.mc,locs:x.locs.map(l=>({n:l.name,m2:l.m2,c:l.cajas}))}))');
      const errs=[]; let n=0; const seen=new Set();
      for(const g of got){
        if(Math.abs((g.pm||0)-(price[g.c]||0))>0.001) errs.push(`Precio de ${g.c}: página ${g.pm}, Excel ${price[g.c]}`);
        if(g.pc && Math.abs(g.pc-Math.round(price[g.c]*g.mc*100)/100)>0.001) errs.push(`Precio por caja de ${g.c}`);
        for(const l of g.locs){ const e=exp[g.c+'|'+l.n]; seen.add(g.c+'|'+l.n); n++;
          if(!e||Math.abs(e.m2-l.m2)>0.005||Math.abs(e.c-l.c)>0.005) errs.push(`Cantidad de ${g.c} en ${l.n}: página ${l.m2} m² / ${l.c}, Excel ${e?e.m2+' m² / '+e.c:'no está'}`); } }
      for(const k in exp) if(!seen.has(k)) errs.push(`Falta en la página: ${k}`);
      // ofertas y mercadería: lo que quedó cargado tiene que ser exactamente lo que se armó
      const embPag=JSON.parse(w.document.getElementById('emb').textContent);
      if(JSON.stringify(embPag.ofertas)!==JSON.stringify(emb.ofertas)) errs.push('Las ofertas de la página no coinciden con las preparadas');
      if(JSON.stringify(embPag.merc)!==JSON.stringify(emb.merc)) errs.push('La mercadería a recibir de la página no coincide con la preparada');
      fin(ok,{productos:got.length,ubicaciones:n,errs});
    }catch(e){ fin(ko,new Error("No pude controlar la página nueva: "+e.message+". No publiqué nada.")); } },700);
    document.body.appendChild(fr); fr.srcdoc=out;
  });
}

/* ---- Paso 1: leer el Excel y armar la página nueva (sin publicar) ---- */
async function preparar(f,onMsg=()=>{}){
  onMsg(`Leyendo ${f.name}…`);
  const XLSX=await loadXLSX();
  const [tpl,cur]=await Promise.all([gh(`/contents/herramientas/pagina-template.html?ref=${BRANCH}`),gh(`/contents/index.html?ref=${BRANCH}`)]);
  const html=b64dec(tpl.content), curHtml=b64dec(cur.content);
  const prev=JSON.parse(curHtml.match(/<script id="emb" type="application\/json">([\s\S]*?)<\/script>/)[1]);
  const js='/*'+html.split('/* ===== Ubicaciones')[1].split('/* ===== Estado')[0]+html.match(/const KW_STRIP[\s\S]*?\nlet busy/)[0].replace('let busy','');
  const parseSheet=new Function('XLSX',js+';return parseSheet;')(XLSX);
  const buf=await f.arrayBuffer();
  const wb=XLSX.read(buf,{type:'array'}), wbD=XLSX.read(buf,{type:'array',cellDates:true});
  const st=parseSheet(XLSX,wb);
  if(!st.rows.length) throw new Error("El archivo no tiene filas de productos.");
  const emb={rows:st.rows,updatedAt:Date.now(),file:f.name};
  const of=leerOfertas(XLSX,wbD,st.rows);
  emb.ofertas = of ? of.out : (prev.ofertas||{});
  const mc=leerMerc(XLSX,wbD);
  emb.merc = mc!=null ? mc : (prev.merc||null);
  emb.nov=novedades(prev,st.rows);
  const out=html.replace('/*EMB*/null',JSON.stringify(emb).replace(/</g,'\\u003c'));
  onMsg("Controlando producto por producto contra el Excel…");
  const ver=await verificar(XLSX,wb,out,emb);
  const nProd=new Set(st.rows.map(r=>r[1]||r[0])).size, nPrev=new Set((prev.rows||[]).map(r=>r[1]||r[0])).size;
  const deps=new Map(); for(const r of st.rows){ const k=String(r[2]||'').trim()||'(sin ubicación)'; const o=deps.get(k)||{n:0,m2:0,cj:0}; o.n++; o.m2+=r[3]||0; o.cj+=r[4]||0; deps.set(k,o); }
  const alertas=[];
  if(nPrev && nProd < nPrev*0.85) alertas.push(`Este Excel tiene ${fmt(nProd)} productos y el anterior tenía ${fmt(nPrev)}. ¿Es el archivo completo?`);
  if(prev.rows && JSON.stringify(prev.rows)===JSON.stringify(st.rows)) alertas.push("El stock es igual al último publicado.");
  return {f,out,emb,ver,of,mc,st,nProd,deps,alertas,sha:cur.sha,ok:!ver.errs.length};
}

/* ---- Resumen para mostrar antes de publicar ---- */
function resumen(p){
  const n=p.emb.nov, nombre=new Map(p.st.rows.map(r=>[r[1],r[0]]));
  const lista=(arr,max=15)=>arr.length?`<ul>${arr.slice(0,max).map(x=>`<li>${x}</li>`).join("")}${arr.length>max?`<li class="sl-mut">y ${arr.length-max} más</li>`:""}</ul>`:"";
  return `<div class="sl">
    ${p.ok?`<p class="sl-ok">✓ Control: ${fmt(p.ver.productos)} productos y ${fmt(p.ver.ubicaciones)} ubicaciones coinciden con el Excel (cantidades, metros y precios). 0 diferencias.</p>`
      :`<p class="sl-err">✗ El control encontró ${p.ver.errs.length} diferencias entre la página y el Excel. No se puede publicar. Mandale el Excel a Claude.</p>${lista(p.ver.errs.map(esc),10)}`}
    ${p.alertas.map(a=>`<p class="sl-warn">⚠️ ${esc(a)}</p>`).join("")}
    <p><b>${esc(p.f.name)}</b>: ${fmt(p.nProd)} productos en ${fmt(p.st.rows.length)} filas.</p>
    <div class="sl-stat"><div><b>${n.nuevos.length}</b>nuevos</div><div><b>${n.agotados.length}</b>agotados</div><div><b>${n.precios.length}</b>precios</div></div>
    <p class="sl-mut">Novedades comparadas con el stock del ${esc(n.desde||"–")}.</p>
    <p>🏷️ Ofertas: ${p.of?`<b>${Object.keys(p.of.out).length}</b> de ${p.of.total} del listado con stock`:`<span class="sl-warn">el Excel no trae hoja de ofertas → quedan las de la última vez (${Object.keys(p.emb.ofertas).length})</span>`}<br>
    📦 Mercadería a recibir: ${p.mc!=null?`<b>${p.mc.length}</b> productos`:`<span class="sl-warn">el Excel no trae esa hoja → queda la de la última vez (${(p.emb.merc||[]).length})</span>`}</p>
    <details><summary>Ver detalle</summary>
      ${n.nuevos.length?`<p><b>Nuevos</b></p>${lista(n.nuevos.map(c=>esc(nombre.get(c)||c)))}`:""}
      ${n.agotados.length?`<p><b>Agotados</b></p>${lista(n.agotados.map(a=>esc(a.n)))}`:""}
      ${n.precios.length?`<p><b>Cambios de precio</b></p>${lista(n.precios.map(x=>`${esc(x.n)}: ${fmtP(x.a)} → ${fmtP(x.b)} (${x.b>x.a?"+":""}${((x.b/x.a-1)*100).toFixed(1)}%)`),40)}`:""}
      <p><b>Por ubicación</b></p><ul>${[...p.deps].map(([k,o])=>`<li>${esc(k)}: ${fmt(o.n)} filas · ${fmt(o.m2,2)} m² · ${fmt(o.cj)} cajas/unid.</li>`).join("")}</ul>
      ${p.of&&p.of.avisos.length?`<p><b>Avisos de ofertas</b></p>${lista(p.of.avisos.map(esc),20)}`:""}
    </details></div>`;
}

/* ---- Paso 2: publicar y esperar a que GitHub termine. Devuelve "ok", "fallo" o "demora". ---- */
async function publicar(p,onMsg=()=>{}){
  const who=SL.who();
  onMsg("Publicando…");
  let sha=p.sha; try{ const cur=await gh(`/contents/index.html?ref=${BRANCH}`); sha=cur.sha; }catch(e){}
  if(p.reintento) p.out=p.out.replace(/"updatedAt":(\d+)/,(x,n)=>`"updatedAt":${Number(n)+1}`);
  const r=await gh(`/contents/index.html`,{method:"PUT",headers:{"Content-Type":"application/json"},body:JSON.stringify({message:`Stock ${fechaAR(Date.now())} (${p.f.name})${who?` — subido por ${who}`:""}`,content:b64enc(p.out),sha,branch:BRANCH})});
  const commit=r.commit.sha;
  const chk=await gh(`/contents/index.html?ref=${commit}`);
  if(b64dec(chk.content)!==p.out) throw new Error("GitHub guardó un archivo distinto al preparado. Volvé a tocar Publicar o avisale a Claude.");
  const t0=Date.now();
  while(Date.now()-t0<6*60*1000){
    onMsg(`✓ Subido. GitHub está publicando la página… (${Math.round((Date.now()-t0)/1000)} s)`);
    await new Promise(ok=>setTimeout(ok,10000));
    let run=null; try{ const j=await gh(`/actions/runs?head_sha=${commit}&per_page=1`); run=j.workflow_runs&&j.workflow_runs[0]; }catch(e){}
    if(run&&run.status==="completed") return run.conclusion==="success"?"ok":"fallo";
  }
  return "demora";
}

/* ---- Probar una clave de GitHub ---- */
async function probarClave(t){
  const r=await fetch(API,{headers:{Authorization:"Bearer "+t,Accept:"application/vnd.github+json"}});
  const j=await r.json().catch(()=>({}));
  if(!r.ok) throw new Error(r.status===401?"La clave no es válida.":(j.message||r.status));
  if(!(j.permissions&&j.permissions.push)) throw new Error("La clave no tiene permiso para escribir en el repositorio (Contents: Read and write).");
  return true;
}

// estilos del resumen
const css=document.createElement("style");
css.textContent=`.sl p{margin:8px 0}.sl ul{margin:6px 0 0;padding-left:20px}.sl-ok{color:#1f8a4c;font-weight:600}.sl-warn{color:#b26a00;font-weight:600}.sl-err{color:#c62828;font-weight:600}.sl-mut{color:#6e6e73;font-size:14px}
.sl-stat{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin:8px 0}.sl-stat div{background:rgba(127,127,127,.12);border-radius:10px;padding:8px;text-align:center}.sl-stat b{display:block;font-size:20px}.sl details summary{cursor:pointer;font-weight:600;margin-top:8px}`;
document.head.appendChild(css);

Object.assign(SL,{API,BRANCH,gh,b64dec,b64enc,fechaAR,preparar,resumen,publicar,probarClave,esc,fmt});
window.SubirLib=SL;
})();
