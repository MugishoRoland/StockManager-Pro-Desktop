"use strict";
/* Couche de stockage de la version bureau : imite l'API IndexedDB utilisée par app.js,
   garde les données en mémoire et les enregistre dans le fichier Excel (via le processus principal). */
async function openDesktopDB(){
  const KEYS={settings:"key",products:"id",movements:"id"};
  const snap=await window.desktopDB.load();
  const data={};for(const s of Object.keys(KEYS)){data[s]=new Map();(snap[s]||[]).forEach(r=>data[s].set(r[KEYS[s]],r))}
  const clone=v=>v===undefined?undefined:structuredClone(v);
  const bar=document.getElementById("dbStatus");let hideT=null;
  window.desktopDB.onStatus(s=>{
    if(!bar)return;clearTimeout(hideT);
    if(s.state==="locked"||s.state==="error"){bar.textContent=s.message;bar.className="dbStatus";}
    else if(s.state==="saving"){bar.textContent="Enregistrement dans le fichier Excel…";bar.className="dbStatus saving";hideT=setTimeout(()=>bar.className="dbStatus hidden",1500)}
    else{bar.className="dbStatus hidden"}
  });
  const pathEl=document.getElementById("dbPath");if(pathEl)pathEl.textContent=snap.path||"";
  const openBtn=document.getElementById("openDbFolder");if(openBtn)openBtn.onclick=()=>window.desktopDB.showFolder();
  let dirty=false;
  const persist=()=>{window.desktopDB.save({settings:[...data.settings.values()],products:[...data.products.values()],movements:[...data.movements.values()]})};
  const later=fn=>setTimeout(fn,0);
  function request(run,writes){
    const req={result:undefined,error:null,onsuccess:null,onerror:null};
    try{req.result=run();if(writes)dirty=true}catch(e){req.error=e}
    later(()=>{if(req.error){req.onerror&&req.onerror({target:req})}else{req.onsuccess&&req.onsuccess({target:req})}});
    return req;
  }
  function store(name){
    const m=data[name];if(!m)throw new Error("Table inconnue : "+name);
    return{
      getAll:()=>request(()=>[...m.values()].map(clone)),
      get:key=>request(()=>clone(m.get(key))),
      put:val=>request(()=>{if(!val||val[KEYS[name]]===undefined)throw new Error("Clé manquante");m.set(val[KEYS[name]],clone(val));return val[KEYS[name]]},true),
      delete:key=>request(()=>{m.delete(key)},true),
      clear:()=>request(()=>{m.clear()},true)
    };
  }
  return{transaction(names){
    const list=Array.isArray(names)?names:[names];list.forEach(n=>{if(!data[n])throw new Error("Table inconnue : "+n)});
    const t={error:null,oncomplete:null,onerror:null,onabort:null,objectStore:n=>{if(!list.includes(n))throw new Error("Table hors transaction : "+n);return store(n)}};
    later(()=>later(()=>{if(dirty){dirty=false;persist()}t.oncomplete&&t.oncomplete({target:t})}));
    return t;
  }};
}
