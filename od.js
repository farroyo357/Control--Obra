/* Control de obra · versión propia (fuera de Claude)
   Reemplaza los servicios que daba Claude por Microsoft OneDrive:
   - inicio de sesión con cuenta Microsoft (MSAL)
   - registro de datos: un archivo JSON por colección en la carpeta de datos de OneDrive (compartida con el equipo)
   - fotos: carpeta "fotos" dentro de la carpeta de datos
   - subida de Excel, protocolos y valorizaciones a tus carpetas de OneDrive (Microsoft Graph)
*/
(function(){
"use strict";
const CFG=window.APP_CFG||{};
const ls={get:k=>{try{return localStorage.getItem(k)}catch(e){return null}},set:(k,v)=>{try{localStorage.setItem(k,v)}catch(e){}},del:k=>{try{localStorage.removeItem(k)}catch(e){}}};
const ok=v=>v&&!/PEGA_AQUI/i.test(v);
const clientId=ok(CFG.clientId)?CFG.clientId:ls.get("obra.clientId");
const datos=ok(CFG.datos)?CFG.datos:ls.get("obra.datos");
const GRAPH="https://graph.microsoft.com/v1.0";
const SC=["Files.ReadWrite.All","User.Read"];
const POLL=15000;

// ---------- pantalla de acceso / configuración
function pantalla(html){let o=document.getElementById("odOv");if(!o){o=document.createElement("div");o.id="odOv";
    o.style.cssText="position:fixed;inset:0;z-index:9999;background:var(--bg,#f4f5f7);display:flex;align-items:center;justify-content:center;padding:16px;overflow:auto;font:16px/1.45 system-ui,-apple-system,Segoe UI,Roboto,sans-serif;color:var(--ink,#15171a)";
    document.body.appendChild(o)}
  o.innerHTML='<div style="max-width:460px;width:100%;background:var(--card,#fff);border:1px solid var(--line,#e3e6ec);border-radius:16px;padding:22px">'+html+'</div>';o.hidden=false;return o}
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"})[c]);
const btn='style="display:block;width:100%;margin-top:14px;padding:13px;border:0;border-radius:10px;background:#1F4E79;color:#fff;font-size:16px;font-weight:700"';
const inp='style="display:block;width:100%;box-sizing:border-box;margin-top:4px;padding:11px;border:1px solid #c9ced8;border-radius:8px;font-size:15px"';
function pantallaConfig(err){const o=pantalla(`<h2 style="margin:0 0 6px">Configurar la app</h2>
  <p style="margin:0 0 12px;color:#5b6475">Se hace una sola vez. Lo ideal es escribirlo en el archivo <b>config.js</b> (así lo toma todo tu equipo). Para probar, puedes pegarlo aquí.</p>
  ${err?`<p style="color:#b3261e;margin:0 0 10px">${esc(err)}</p>`:""}
  <label>Id. de aplicación (cliente) de Microsoft<input id="odCid" ${inp} value="${esc(clientId||"")}" placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"></label>
  <label style="display:block;margin-top:10px">Enlace de la carpeta de datos en OneDrive<input id="odDat" ${inp} value="${esc(datos||"")}" placeholder="https://1drv.ms/f/..."></label>
  <button id="odGo" ${btn}>Guardar y continuar</button>`);
  o.querySelector("#odGo").onclick=()=>{ls.set("obra.clientId",o.querySelector("#odCid").value.trim());ls.set("obra.datos",o.querySelector("#odDat").value.trim());ls.del("obra.root");location.reload()}}
if(!clientId||!datos){document.addEventListener("DOMContentLoaded",()=>pantallaConfig());window.claude={use:()=>new Promise(()=>{})};return}

// ---------- sesión Microsoft
const app=new msal.PublicClientApplication({auth:{clientId,authority:"https://login.microsoftonline.com/common",redirectUri:location.origin+location.pathname},cache:{cacheLocation:"localStorage"}});
let account=null;
const ready=(async()=>{await app.initialize();const r=await app.handleRedirectPromise().catch(e=>{console.warn(e);return null});
  account=(r&&r.account)||app.getActiveAccount()||app.getAllAccounts()[0]||null;if(account)app.setActiveAccount(account);
  if(!account){await new Promise(res=>{const go=()=>{const o=pantalla(`<h2 style="margin:0 0 6px">Control de obra</h2><p style="margin:0;color:#5b6475">Saneamiento Señor Cautivo · conexiones, línea y buzones.</p>
      <p style="margin:14px 0 0">Entra con tu cuenta Microsoft (la misma de OneDrive). Tus datos se guardan en la carpeta compartida del proyecto.</p><button id="odIn" ${btn}>Iniciar sesión con Microsoft</button>
      <button id="odCfg" style="margin-top:10px;background:none;border:0;color:#1F4E79;text-decoration:underline">Cambiar configuración</button>`);
      o.querySelector("#odIn").onclick=()=>app.loginRedirect({scopes:SC,prompt:"select_account"});o.querySelector("#odCfg").onclick=()=>pantallaConfig()};
      document.readyState==="loading"?document.addEventListener("DOMContentLoaded",go):go()})}
  return account})();
// Renovación de la sesión: al abrir la app se renueva sola (todavía no hay nada escrito). Después NUNCA se sale de la página
// por sí sola (antes el sondeo de 15 s redirigía a Microsoft y se perdía lo que estabas escribiendo): muestra un aviso y lo
// registrado queda guardado en el celular hasta que tocas "Renovar sesión".
let arranque=true,avisoS=null;
const esInter=e=>e instanceof msal.InteractionRequiredAuthError||/interaction_required|consent_required|login_required|no_tokens_found|monitor_window_timeout/.test(String(e&&(e.errorCode||e.message||e)));
function avisoSesion(){if(avisoS)return;avisoS=document.createElement("div");avisoS.setAttribute("role","alert");
  avisoS.style.cssText="position:fixed;left:8px;right:8px;top:8px;z-index:99999;background:#7a4b00;color:#fff;border-radius:12px;padding:12px 14px;font:15px/1.35 system-ui,sans-serif;box-shadow:0 6px 24px rgba(0,0,0,.3);display:flex;gap:10px;align-items:center;flex-wrap:wrap";
  avisoS.innerHTML='<span style="flex:1 1 220px">Tu sesión de Microsoft venció. Lo que registres <b>no se pierde</b>: queda guardado en este celular y se sube al renovar.</span><button type="button" style="min-height:44px;padding:8px 14px;border:0;border-radius:10px;background:#fff;color:#7a4b00;font-weight:700">Renovar sesión</button>';
  let intentos=0;avisoS.querySelector("button").onclick=async()=>{intentos++;
    try{const r=await app.acquireTokenPopup({scopes:SC,account});if(r&&r.account){account=r.account;app.setActiveAccount(account)}avisoS.remove();avisoS=null;sondeo()}
    catch(e){if(intentos>=2){savePend();await app.acquireTokenRedirect({scopes:SC,account})}else avisoS.querySelector("span").innerHTML="No se abrió la ventana de Microsoft. Termina lo que estás escribiendo y toca otra vez <b>Renovar sesión</b>."}};
  (document.body||document.documentElement).appendChild(avisoS)}
async function token(){await ready;try{const t=(await app.acquireTokenSilent({scopes:SC,account})).accessToken;arranque=false;return t}
  catch(e){if(esInter(e)){if(arranque){await app.acquireTokenRedirect({scopes:SC,account});await new Promise(()=>{})}
      avisoSesion();const x=new Error("sesion_vencida");x.status=401;x.sesion=true;throw x}throw e}}
async function g(path,opt={}){const t=await token();const r=await fetch(/^https?:/.test(path)?path:GRAPH+path,{...opt,headers:{Authorization:"Bearer "+t,...(opt.headers||{})}});
  if(!r.ok&&!opt.allow?.includes(r.status)){let b="";try{b=await r.text()}catch(e){}const e=new Error("Graph "+r.status+": "+b.slice(0,300));e.status=r.status;throw e}return r}
const gj=async(p,o)=>(await g(p,o)).json();
window.odSalir=async()=>{await app.logoutRedirect({account})};

// ---------- carpeta de datos
let D=null,F=null,FOT=null,OWNER=false;
const enc=s=>"u!"+btoa(unescape(encodeURIComponent(s))).replace(/=+$/,"").replace(/\//g,"_").replace(/\+/g,"-");
const root=(async()=>{await ready;const c=ls.get("obra.root");if(c){try{const x=JSON.parse(c);if(x.src===datos){D=x.d;F=x.f}}catch(e){}}
  if(!F&&/^id:/i.test(datos)){const[,d,f]=datos.split(":");D=d;F=f;try{await gj(`/drives/${D}/items/${F}?$select=id`)}catch(e){pantallaConfig("No se pudo abrir la carpeta de datos: pide al dueño que la comparta contigo con permiso de edición.");await new Promise(()=>{})}}
  if(!F){let it;try{it=/^https?:/i.test(datos)?await gj("/shares/"+enc(datos)+"/driveItem"):await gj("/me/drive/root:/"+datos.replace(/^\/+|\/+$/g,"").split("/").map(encodeURIComponent).join("/"))}
    catch(e){document.readyState==="loading"?document.addEventListener("DOMContentLoaded",()=>pantallaConfig("No se pudo abrir la carpeta de datos: revisa el enlace y que esté compartida contigo con permiso de edición.")):pantallaConfig("No se pudo abrir la carpeta de datos: revisa el enlace y que esté compartida contigo con permiso de edición.");await new Promise(()=>{})}
    D=it.parentReference?.driveId||it.remoteItem?.parentReference?.driveId;F=it.remoteItem?.id||it.id;ls.set("obra.root",JSON.stringify({src:datos,d:D,f:F}))}
  try{const dv=await gj(`/drives/${D}?$select=owner`);const me=await gj("/me?$select=id");OWNER=String(dv.owner?.user?.id||"").toLowerCase()===String(me.id||"").toLowerCase()}catch(e){OWNER=false}
  const o=document.getElementById("odOv");if(o)o.hidden=true;return{D,F}})();

// ---------- registro (colecciones en JSON con control de versiones eTag)
const C={};const col=n=>C[n]||(C[n]={n,docs:{},etag:null,id:null,loaded:false,loading:null,subs:new Set(),dsubs:new Map(),chain:Promise.resolve()});
const PKEY="obra.pend";let pend=[];try{pend=JSON.parse(ls.get(PKEY)||"[]")}catch(e){pend=[]}
const savePend=()=>ls.set(PKEY,JSON.stringify(pend));
const clone=o=>JSON.parse(JSON.stringify(o??null));
const rid=()=>{const a="abcdefghijklmnopqrstuvwxyz0123456789";let s="";for(let i=0;i<20;i++)s+=a[Math.floor(Math.random()*36)];return s};
function aplicar(docs,op){if(op.t==="set")docs[op.id]=clone(op.data);else if(op.t==="update"){if(!docs[op.id])throw Object.assign(new Error("not_found"),{code:"not_found"});const d={...docs[op.id]};for(const[k,v]of Object.entries(op.data)){if(v&&typeof v==="object"&&v.__delete__)delete d[k];else d[k]=clone(v)}docs[op.id]=d}else if(op.t==="delete")delete docs[op.id]}
function avisar(c){const snap={docs:Object.entries(c.docs).map(([id,d])=>({id,exists:true,data:()=>clone(d)})),get size(){return this.docs.length},empty:!Object.keys(c.docs).length};
  c.subs.forEach(s=>{try{s.cb(snap)}catch(e){console.error(e)}});c.dsubs.forEach((set,id)=>set.forEach(s=>{try{s.cb({id,exists:id in c.docs,data:()=>clone(c.docs[id])})}catch(e){console.error(e)}}))}
async function cargar(c,force){if(c.loading&&!force)return c.loading;return c.loading=(async()=>{await root;
  let it=null;try{it=await gj(`/drives/${D}/items/${F}:/${encodeURIComponent(c.n+".json")}?$select=id,eTag`)}catch(e){if(e.status!==404)throw e}
  if(!it){c.docs={};c.etag=null;c.id=null}else if(it.eTag!==c.etag){const r=await g(`/drives/${D}/items/${it.id}/content`);const j=await r.json().catch(()=>({}));const base=j&&j.docs||{};
    const loc=pend.filter(p=>p.c===c.n);for(const p of loc){try{aplicar(base,p)}catch(e){}}c.docs=base;c.etag=it.eTag;c.id=it.id}
  c.loaded=true;avisar(c)})().finally(()=>{c.loading=null})}
async function guardar(c){// sube el archivo con las operaciones pendientes de esta colección, reintentando si otro usuario escribió antes
  for(let k=0;k<6;k++){const ops=pend.filter(p=>p.c===c.n);if(!ops.length)return;
    let base={},etag=null,id=null;
    try{const it=await gj(`/drives/${D}/items/${F}:/${encodeURIComponent(c.n+".json")}?$select=id,eTag`);etag=it.eTag;id=it.id;const r=await g(`/drives/${D}/items/${it.id}/content`);base=((await r.json().catch(()=>({})))||{}).docs||{}}catch(e){if(e.status!==404)throw e}
    for(const p of ops){try{aplicar(base,p)}catch(e){}}
    const body=JSON.stringify({coleccion:c.n,actualizado:new Date().toISOString(),docs:base});
    const r=await g(`/drives/${D}/items/${F}:/${encodeURIComponent(c.n+".json")}:/content`,{method:"PUT",headers:{"Content-Type":"application/json",...(etag?{"If-Match":etag}:{"If-None-Match":"*"})},body,allow:[409,412]});
    if(r.status===412||r.status===409)continue;
    const j=await r.json();const done=new Set(ops);pend=pend.filter(p=>!done.has(p));savePend();
    c.docs=base;for(const p of pend.filter(p=>p.c===c.n)){try{aplicar(c.docs,p)}catch(e){}}c.etag=j.eTag;c.id=j.id;avisar(c);return}
  throw new Error("Demasiados intentos de guardado")}
function escribir(cn,op){const c=col(cn);if(op.t==="update"&&c.loaded&&!c.docs[op.id])return Promise.reject(Object.assign(new Error("not_found"),{code:"not_found"}));
  const p={...op,c:cn,ts:Date.now()};pend.push(p);savePend();try{aplicar(c.docs,p)}catch(e){}avisar(c);
  const run=c.chain.then(()=>guardar(c));c.chain=run.catch(()=>{});
  return run.catch(e=>{if(e.status>=400&&e.status<500&&e.status!==429&&e.status!==401){pend=pend.filter(x=>x!==p);savePend();throw e}/* sin conexión: queda pendiente y se reintenta */})}
let tick=null;async function sondeo(){if(document.hidden)return;await root;
  try{if(pend.length){const cs=[...new Set(pend.map(p=>p.c))];for(const n of cs){const c=col(n);c.chain=c.chain.then(()=>guardar(c)).catch(()=>{})}}
    const L=await gj(`/drives/${D}/items/${F}/children?$select=id,name,eTag&$top=999`);const E={};(L.value||[]).forEach(x=>E[x.name]=x.eTag);
    for(const c of Object.values(C)){if(!(c.subs.size||c.dsubs.size))continue;if(E[c.n+".json"]!==c.etag&&!pend.some(p=>p.c===c.n))await cargar(c,true)}}catch(e){console.warn("sondeo",e)}}
function iniciarSondeo(){if(!tick){tick=setInterval(sondeo,POLL);document.addEventListener("visibilitychange",()=>{if(!document.hidden)sondeo()});window.addEventListener("online",sondeo)}}
function docRef(path){const[cn,id]=path.split("/");const c=col(cn);return{id,
  get:async()=>{if(!c.loaded)await cargar(c);return{id,exists:id in c.docs,data:()=>clone(c.docs[id])}},
  set:d=>escribir(cn,{t:"set",id,data:clone(d)}),update:d=>escribir(cn,{t:"update",id,data:clone(d)}),delete:()=>escribir(cn,{t:"delete",id}),
  onSnapshot:(cb,err)=>{const s={cb};if(!c.dsubs.has(id))c.dsubs.set(id,new Set());c.dsubs.get(id).add(s);iniciarSondeo();
    (c.loaded?Promise.resolve().then(()=>cb({id,exists:id in c.docs,data:()=>clone(c.docs[id])})):cargar(c)).catch(e=>err&&err(e));return()=>c.dsubs.get(id)?.delete(s)}}}
const db={doc:docRef,collection:cn=>{const c=col(cn);return{doc:id=>docRef(cn+"/"+id),
  add:async d=>{const id=rid();await escribir(cn,{t:"set",id,data:clone(d)});return{id}},
  get:async()=>{if(!c.loaded)await cargar(c);return{docs:Object.entries(c.docs).map(([id,d])=>({id,exists:true,data:()=>clone(d)}))}},
  onSnapshot:(cb,err)=>{const s={cb};c.subs.add(s);iniciarSondeo();(c.loaded?Promise.resolve().then(()=>avisar(c)):cargar(c)).catch(e=>err&&err(e));return()=>c.subs.delete(s)}}}};

// ---------- fotos y archivos (antes "assets" de Claude): carpeta fotos/ dentro de la carpeta de datos
async function fotos(){if(FOT)return FOT;await root;try{FOT=(await gj(`/drives/${D}/items/${F}:/fotos?$select=id`)).id}catch(e){if(e.status!==404)throw e;
  FOT=(await gj(`/drives/${D}/items/${F}/children`,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({name:"fotos",folder:{},"@microsoft.graph.conflictBehavior":"replace"})})).id}return FOT}
async function subirBytes(driveId,parentId,name,blob,conflict){conflict=conflict||"replace";
  if(blob.size<=3.5e6){const r=await g(`/drives/${driveId}/items/${parentId}:/${encodeURIComponent(name)}:/content?@microsoft.graph.conflictBehavior=${conflict}`,{method:"PUT",headers:{"Content-Type":blob.type||"application/octet-stream"},body:blob});return r.json()}
  const s=await gj(`/drives/${driveId}/items/${parentId}:/${encodeURIComponent(name)}:/createUploadSession`,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({item:{"@microsoft.graph.conflictBehavior":conflict}})});
  const CH=327680*10;let last;for(let i=0;i<blob.size;i+=CH){const part=blob.slice(i,Math.min(blob.size,i+CH));last=await fetch(s.uploadUrl,{method:"PUT",headers:{"Content-Range":`bytes ${i}-${i+part.size-1}/${blob.size}`},body:part});if(!last.ok&&last.status!==202)throw new Error("Subida "+last.status)}return last.json()}
const URLS=new Map();window.odUrlDe=id=>urlDe(id);
// plano base (privado): vive en la carpeta de datos de OneDrive, nunca en GitHub
window.odLeerDatos=async name=>{await root;const r=await g(`/drives/${D}/items/${F}:/${encodeURIComponent(name)}:/content`);return r.blob()};
window.odSubirDatos=async(name,blob)=>{await root;return subirBytes(D,F,name,blob,"replace")};
async function urlDe(id){if(URLS.has(id))return URLS.get(id);const p=(async()=>{await fotos();const r=await g(`/drives/${D}/items/${FOT}:/${encodeURIComponent(id)}:/content`);return URL.createObjectURL(await r.blob())})();URLS.set(id,p);p.catch(()=>URLS.delete(id));return p}
const assets={upload:async(blob)=>{const f=await fotos();const id=rid()+rid().slice(0,12);await subirBytes(D,f,id,blob);const u=URL.createObjectURL(blob);URLS.set(id,Promise.resolve(u));return{id,url:"/_blob/"+id,sizeBytes:blob.size,contentType:blob.type||"application/octet-stream"}},
  delete:async id=>{const f=await fotos();await g(`/drives/${D}/items/${f}:/${encodeURIComponent(id)}`,{method:"DELETE",allow:[404]})},list:async()=>({assets:[],usage:{}})};
// las imágenes y enlaces "/_blob/<id>" de la app se resuelven contra OneDrive
const BL=/(^|\/)_blob\/([^/?#]+)/;
function fijar(n){if(n.nodeType!==1)return;const L=n.matches?.("img[src*='_blob/'],a[href*='_blob/']")?[n]:[];n.querySelectorAll?.("img[src*='_blob/'],a[href*='_blob/']").forEach(x=>L.push(x));
  for(const e of L){if(e.tagName==="IMG"){const m=BL.exec(e.getAttribute("src")||"");if(!m)continue;const id=m[2];e.setAttribute("data-blob",id);e.removeAttribute("src");urlDe(id).then(u=>{if(e.getAttribute("data-blob")===id)e.src=u}).catch(()=>{e.alt="(foto no disponible)"})}
    else{const m=BL.exec(e.getAttribute("href")||"");if(!m)continue;e.setAttribute("data-blob",m[2]);e.setAttribute("href","#");e.removeAttribute("target")}}}
new MutationObserver(ms=>ms.forEach(m=>{m.addedNodes.forEach(fijar);if(m.type==="attributes")fijar(m.target)})).observe(document.documentElement,{childList:true,subtree:true,attributes:true,attributeFilter:["src","href"]});
document.addEventListener("click",e=>{const a=e.target.closest&&e.target.closest("a[data-blob]");if(!a)return;e.preventDefault();const w=window.open("","_blank");urlDe(a.getAttribute("data-blob")).then(u=>{if(w)w.location=u;else location.href=u}).catch(()=>{if(w)w.close();alert("No se pudo abrir el archivo")})},true);

// ---------- descargas
const downloads={save:async({filename,data})=>{const b=data instanceof Blob?data:new Blob([data]);const u=URL.createObjectURL(b);const a=document.createElement("a");a.href=u;a.download=filename||"archivo";document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),60000);return{ok:true}}};

// ---------- OneDrive (antes conector Microsoft 365 de Claude)
const b64blob=(b64,type)=>{const bin=atob(b64);const u=new Uint8Array(bin.length);for(let i=0;i<bin.length;i++)u[i]=bin.charCodeAt(i);return new Blob([u],{type:type||"application/octet-stream"})};
const ferr=(e)=>Object.assign(new Error(String(e&&e.message||e)),{code:"tool_error",retryable:e&&(e.status===429||e.status>=500)});
const mcp={callTool:async(server,tool,i)=>{try{
  if(tool==="sharepoint_upload_file"){const blob=i.contentBase64?b64blob(i.contentBase64):new Blob([i.content||""],{type:"text/plain"});const r=await subirBytes(i.driveId,i.parentItemId,i.filename,blob,i.conflictBehavior||"fail");return{payload:{id:r.id,name:r.name,webUrl:r.webUrl}}}
  if(tool==="sharepoint_create_folder"){const r=await gj(`/drives/${i.driveId}/items/${i.parentItemId}/children`,{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({name:i.name,folder:{},"@microsoft.graph.conflictBehavior":i.conflictBehavior||"fail"})});return{payload:{id:r.id,name:r.name,webUrl:r.webUrl}}}
  if(tool==="sharepoint_folder_search"){await root;const r=await gj(`/drives/${D}/root/search(q='${encodeURIComponent(String(i.name).replace(/'/g,"''"))}')?$top=200&$select=id,name,folder,parentReference`);
    const out=(r.value||[]).filter(x=>x.folder).map(x=>({id:x.id,name:x.name,folderPath:decodeURIComponent(String(x.parentReference?.path||"").replace(/^.*?root:\/?/,""))}));return{payload:out}}
  throw new Error("Herramienta no disponible: "+tool)}catch(e){if(/locked|resourceLocked|423/i.test(String(e.message)))throw Object.assign(ferr(e),{message:"The resource is locked"});throw ferr(e)}},
  watchTool:()=>()=>{}};

// ---------- usuario
const user={me:async()=>{await ready;return{id:account.localAccountId||account.homeAccountId,name:account.name||account.username}},isOwner:async()=>{await root;return true}, // todo el equipo con permiso de edición puede subir a OneDrive
  esPropietario:async()=>{await root;return OWNER},
  profiles:async ids=>{const c=col("usuarios");if(!c.loaded)await cargar(c).catch(()=>{});const me=account.localAccountId||account.homeAccountId;const o={};ids.forEach(id=>{if(c.docs[id]||id===me)o[id]={name:(c.docs[id]||{}).name||account.name,isMe:id===me,guest:false}});return o}};
// registra el nombre del usuario para mostrarlo en los registros del equipo
root.then(async()=>{const id=account.localAccountId||account.homeAccountId;const c=col("usuarios");await cargar(c).catch(()=>{});const u=c.docs[id];const hoy=new Date().toISOString().slice(0,10);if(!u||u.name!==(account.name||account.username)||u.ult!==hoy)db.doc("usuarios/"+id).set({name:account.name||account.username,email:account.username||"",ult:hoy}).catch(()=>{})});

const NS={db,assets,downloads,mcp,user};
window.claude={use:async n=>{if(!(n in NS))return null;await root;return NS[n]}};
window.odEstado=()=>({pendientes:pend.length,carpeta:{D,F},propietario:OWNER,usuario:account&&account.name});
})();
