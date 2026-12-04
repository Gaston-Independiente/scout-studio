/* ===== Scout Studio · capa de conexión con Apps Script (reemplaza window.claude) ===== */
(function(){
const hasGAS=()=>!!(window.google&&google.script&&google.script.run);
window.GAS=(fn,...a)=>new Promise((ok,ko)=>{if(!hasGAS()){ko(new Error('Esta página tiene que abrirse desde el enlace de la aplicación web.'));return}
  const r=google.script.run.withSuccessHandler(ok).withFailureHandler(e=>ko(e&&e.message?e:new Error(String(e))));
  if(typeof r[fn]!=='function'){ko(new Error('Falta la función '+fn+' en Code.gs'));return}r[fn](...a)});
const run=window.GAS;
const store={players:{},notes:{},flags:{}};const subs={players:new Set(),notes:new Set()};
let docsReady=false;
const snapOf=col=>({docs:Object.keys(store[col]).map(id=>({id,data:()=>store[col][id]}))});
const fire=col=>subs[col].forEach(f=>{try{f(snapOf(col))}catch(e){console.error(e)}});
async function loadDocs(){
  try{const d=JSON.parse(await run('apiDocs'));store.players=d.players||{};store.notes=d.notes||{};store.flags=d.flags||{}}
  catch(e){console.error(e);if(!hasGAS()){window.__gasOff=true}}
  docsReady=true;
  if(!Object.keys(store.players).length&&!store.flags.seeded&&hasGAS()){await seed()}
  fire('players');fire('notes')}
async function upImg(dataUrl){const m=/^data:([^;]+);base64,(.*)$/.exec(dataUrl);const r=JSON.parse(await run('apiSubirImg',m[2],m[1]));return r.id}
async function seed(){
  store.flags.seeded=1;try{await run('apiSet','flags','seeded','1')}catch(e){}
  let n=0;
  for(const p of window.__SEED_DB||[]){
    const id=p.__id;if(store.players[id])continue;const o={...p};delete o.__id;
    try{if(o.__foto){o.foto=await upImg(o.__foto)}}catch(e){console.error(e);o.foto=''}delete o.__foto;
    store.players[id]=o;n++;try{await run('apiSet','players',id,JSON.stringify(o))}catch(e){console.error(e)}}
  return n}
window.restaurarSeed=async()=>{const n=await seed();fire('players');return n};
const sofaDocs=[];let meta=null,sofaSubs=new Set(),metaSubs=new Set(),posdSubs=new Set(),POSDm={},loading=null;
const sofaSnap=()=>({docs:sofaDocs.map(d=>({id:d.id,data:()=>d.data}))});
const fireSofa=()=>{sofaSubs.forEach(f=>f(sofaSnap()));posdSubs.forEach(f=>f({docs:[{id:'p_0',data:()=>({m:POSDm})}]}))};
const fireMeta=()=>metaSubs.forEach(f=>f({exists:!!meta,data:()=>meta}));
/* caché en el navegador para abrir rápido */
const IDB={open(){return new Promise((ok,ko)=>{try{const r=indexedDB.open('scoutstudio',1);r.onupgradeneeded=()=>r.result.createObjectStore('kv');r.onsuccess=()=>ok(r.result);r.onerror=()=>ko(r.error)}catch(e){ko(e)}})},
 async get(k){try{const db=await this.open();return await new Promise(ok=>{const q=db.transaction('kv').objectStore('kv').get(k);q.onsuccess=()=>ok(q.result);q.onerror=()=>ok(null)})}catch(e){return null}},
 async set(k,v){try{const db=await this.open();await new Promise(ok=>{const t=db.transaction('kv','readwrite');t.objectStore('kv').put(v,k);t.oncomplete=()=>ok();t.onerror=()=>ok()})}catch(e){}}};
function addLiga(nombre,orden,res){
  for(let i=sofaDocs.length-1;i>=0;i--)if(sofaDocs[i].data.liga===nombre)sofaDocs.splice(i,1);
  for(let i=0,c=0;i<res.rows.length;i+=100,c++)sofaDocs.push({id:'c'+orden+'_'+String(c).padStart(2,'0'),data:{liga:nombre,orden,rows:res.rows.slice(i,i+100)}});
  Object.assign(POSDm,res.pd||{})}
async function loadSofa(force){
  if(loading)return loading;
  loading=(async()=>{
    let m;try{m=JSON.parse(await run('apiMeta'))}catch(e){console.error(e);window.__sofaErr=e.message;fireMeta();fireSofa();return}
    meta={ligas:m.ligas,updated:m.updated,ligaUpd:m.ligaUpd};fireMeta();
    sofaDocs.length=0;POSDm={};
    const cached=force?null:await IDB.get('sofa');
    if(cached&&cached.stamp===m.stamp){cached.docs.forEach(d=>sofaDocs.push(d));POSDm=cached.pd||{};fireSofa();return}
    for(let i=0;i<m.ligas.length;i++){
      try{const res=JSON.parse(await run('apiLiga',m.ligas[i]));addLiga(m.ligas[i],i,res);fireSofa()}catch(e){console.error(e);window.__sofaErr=e.message}}
    if(!window.__sofaErr)IDB.set('sofa',{stamp:m.stamp,docs:sofaDocs.map(d=>d),pd:POSDm});
  })().finally(()=>{loading=null});
  return loading}
window.__reloadSofa=async()=>{window.__sofaErr=null;await loadSofa(true)};
const DBx={
 collection(n){return{
  onSnapshot(cb){
   if(n==='players'||n==='notes'){subs[n].add(cb);if(!docsReady)loadDocs();else setTimeout(()=>cb(snapOf(n)),0)}
   else if(n==='sofa'){sofaSubs.add(cb);loadSofa()}
   else if(n==='posd'){posdSubs.add(cb)}
   else if(n==='fotos'){setTimeout(()=>cb({docs:[]}),0)}
   return()=>{};},
  async get(){if(n==='sofa')return sofaSnap();return{docs:[]}}}},
 doc(path){const[n,id]=path.split('/');return{
  onSnapshot(cb){if(n==='sofa_meta'){metaSubs.add(cb);if(meta)setTimeout(fireMeta,0)}return()=>{}},
  async set(data){
   if(n==='players'||n==='notes'){store[n][id]=JSON.parse(JSON.stringify(data));fire(n);
    try{await run('apiSet',n,id,JSON.stringify(data))}catch(e){console.error(e);throw e}}},
  async delete(){if(n==='players'||n==='notes'){delete store[n][id];fire(n);try{await run('apiDelete',n,id)}catch(e){console.error(e);throw e}}}}}};
const b64=blob=>new Promise((ok,ko)=>{const r=new FileReader();r.onload=()=>ok(String(r.result).split(',')[1]);r.onerror=ko;r.readAsDataURL(blob)});
const IMGURL={};
const ASSETSx={async upload(blob){const r=JSON.parse(await run('apiSubirImg',await b64(blob),blob.type||'image/png'));IMGURL[r.id]=r.url;return{id:r.id,url:r.url,contentType:blob.type}}};
const DLx={async save({filename,data}){
  const r=JSON.parse(await run('apiGuardarPdf',filename,await b64(data)));
  try{const a=document.createElement('a');a.href=URL.createObjectURL(data);a.download=filename;document.body.appendChild(a);a.click();setTimeout(()=>{a.remove()},500)}catch(e){}
  window.__lastPdf=r;return r}};
window.claude={use:async n=>({db:DBx,assets:ASSETSx,downloads:DLx}[n]||null)};
window.blobUrl=id=>!id?'':/^(data:|https?:)/.test(id)?id:(IMGURL[id]||'https://lh3.googleusercontent.com/d/'+id);
})();
