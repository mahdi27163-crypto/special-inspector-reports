/* Special Inspector Reports PWA runtime. Local data stays on this device. */
(()=>{
'use strict';
const DB_NAME='special-inspector-reports',DB_VERSION=1;
const STORES={meta:'meta',credentials:'credentials',queue:'queue'};
let dbPromise=null,sessionToken='',installPrompt=null,activeSnapshotUser='';
const BRIDGE_URL=(window.APP_CONFIG&&window.APP_CONFIG.GAS_BRIDGE_URL)||'';
const PARENT_ORIGIN=(window.APP_CONFIG&&window.APP_CONFIG.PARENT_ORIGIN)||location.origin;
let bridgeFrame=null, bridgeReady=null, bridgeOrigin='', bridgeWaiters=new Map(), bridgeSeq=0;
function openDB(){if(dbPromise)return dbPromise;dbPromise=new Promise((resolve,reject)=>{const req=indexedDB.open(DB_NAME,DB_VERSION);req.onupgradeneeded=()=>{const d=req.result;if(!d.objectStoreNames.contains(STORES.meta))d.createObjectStore(STORES.meta);if(!d.objectStoreNames.contains(STORES.credentials))d.createObjectStore(STORES.credentials,{keyPath:'username'});if(!d.objectStoreNames.contains(STORES.queue))d.createObjectStore(STORES.queue,{keyPath:'id'});};req.onsuccess=()=>resolve(req.result);req.onerror=()=>reject(req.error||new Error('ذخیره‌سازی محلی در دسترس نیست.'));});return dbPromise;}
async function tx(store,mode,work){const d=await openDB();return new Promise((resolve,reject)=>{const t=d.transaction(store,mode),s=t.objectStore(store);let result;try{result=work(s,t);}catch(e){reject(e);return;}t.oncomplete=()=>resolve(result);t.onerror=()=>reject(t.error);t.onabort=()=>reject(t.error||new Error('تراکنش محلی ناموفق بود.'));});}
const get=(store,key)=>tx(store,'readonly',s=>new Promise((resolve,reject)=>{const r=s.get(key);r.onsuccess=()=>resolve(r.result);r.onerror=()=>reject(r.error);}));
const put=(store,value,key)=>tx(store,'readwrite',s=>{s.put(value,key);});
const all=(store)=>tx(store,'readonly',s=>new Promise((resolve,reject)=>{const r=s.getAll();r.onsuccess=()=>resolve(r.result||[]);r.onerror=()=>reject(r.error);}));
const del=(store,key)=>tx(store,'readwrite',s=>s.delete(key));
function uuid(){return crypto.randomUUID?crypto.randomUUID():'local-'+Date.now().toString(36)+'-'+Math.random().toString(36).slice(2);}
function b64(a){return btoa(String.fromCharCode(...new Uint8Array(a)));}
async function derive(password,salt){const enc=new TextEncoder(),key=await crypto.subtle.importKey('raw',enc.encode(password),'PBKDF2',false,['deriveBits']);return b64(await crypto.subtle.deriveBits({name:'PBKDF2',salt:enc.encode(salt),iterations:180000,hash:'SHA-256'},key,256));}
function ensureBridge(){
 if(!BRIDGE_URL) return Promise.reject(new TypeError('نشانی ارتباط Apps Script تنظیم نشده است.'));
 if(bridgeReady) return bridgeReady;
 bridgeReady=new Promise((resolve,reject)=>{
  const frame=document.createElement('iframe');
  frame.title='ارتباط با سرور';
  frame.setAttribute('aria-hidden','true');
  frame.style.cssText='position:absolute;width:1px;height:1px;left:-10px;bottom:-10px;border:0;opacity:0;pointer-events:none';
  bridgeFrame=frame;
  let settled=false, timer=setTimeout(()=>{if(!settled){settled=true;bridgeReady=null;reject(new Error('پل ارتباطی Apps Script پاسخ نداد. آدرس Web App و انتشار نسخه جدید را بررسی کنید.'));}},25000);
  function onMessage(event){
   if(event.source!==frame.contentWindow) return;
   const m=event.data||{};
   if(event.origin===PARENT_ORIGIN || event.origin==='null') return;
   // Accept only the Apps Script HTML-service origin after its documented redirect.
   let bridgeHost='';
   try{bridgeHost=new URL(event.origin).hostname;}catch(e){return;}
   if(bridgeHost!=='script.google.com' && !bridgeHost.endsWith('-script.googleusercontent.com')) return;
   if(m.type==='SIR_READY'&&m.nonce===nonce){bridgeOrigin=event.origin;settled=true;clearTimeout(timer);window.removeEventListener('message',onMessage);resolve(frame);}
  }
  const nonce=(crypto.randomUUID?crypto.randomUUID():String(Date.now())+Math.random());
  window.addEventListener('message',onMessage);
  frame.src=BRIDGE_URL;
  document.body.appendChild(frame);
  frame.addEventListener('load',()=>frame.contentWindow.postMessage({type:'SIR_PING',nonce},'*'));
  // Apps Script may perform a redirect after the initial load; retry the handshake.
  const retry=setInterval(()=>{if(settled){clearInterval(retry);return;}try{frame.contentWindow.postMessage({type:'SIR_PING',nonce},'*');}catch(e){}},700);
  setTimeout(()=>clearInterval(retry),26000);
 });
 return bridgeReady;
}
function remoteCall(fn,...args){
 return ensureBridge().then(frame=>new Promise((resolve,reject)=>{
  const id='rpc-'+(++bridgeSeq)+'-'+Date.now();
  const timer=setTimeout(()=>{bridgeWaiters.delete(id);reject(new Error('پاسخ سرور دریافت نشد؛ اتصال یا نشست را بررسی کنید.'));},60000);
  bridgeWaiters.set(id,{resolve,reject,timer});
  frame.contentWindow.postMessage({type:'SIR_CALL',id,action:fn,args},bridgeOrigin||'*');
 })).catch(e=>{throw e;});
}
window.addEventListener('message',event=>{
 const frame=bridgeFrame;
 if(!frame||event.source!==frame.contentWindow||!bridgeOrigin||event.origin!==bridgeOrigin) return;
 const m=event.data||{};
 if(m.type!=='SIR_RESULT'||!m.id) return;
 const w=bridgeWaiters.get(m.id);if(!w)return;
 clearTimeout(w.timer);bridgeWaiters.delete(m.id);
 if(m.ok)w.resolve(m.data);
 else {const e=new Error(m.error||'عملیات در سرور ناموفق بود.');e.remote=true;w.reject(e);}
});
async function cacheSnapshot(snapshot){if(snapshot&&snapshot.user)await put(STORES.meta,snapshot,'snapshot');}
async function getSnapshot(){return get(STORES.meta,'snapshot');}
async function getQueue(){return (await all(STORES.queue)).sort((a,b)=>a.createdAt-b.createdAt);}
function jalaliToISO(value){const m=String(value||'').match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);if(!m)return '';const jy=+m[1],jm=+m[2],jd=+m[3],fmt=new Intl.DateTimeFormat('en-US-u-ca-persian-nu-latn',{timeZone:'UTC',year:'numeric',month:'numeric',day:'numeric'});const start=Date.UTC(jy+621,2,19),end=Date.UTC(jy+622,3,2);for(let t=start;t<=end;t+=86400000){const d=new Date(t),p={};fmt.formatToParts(d).forEach(x=>{if(['year','month','day'].includes(x.type))p[x.type]=+x.value;});if(p.year===jy&&p.month===jm&&p.day===jd)return d.toISOString().slice(0,10);}return '';}
function recalc(s){const r=s.reports||[];s.stats={count:r.length,inspected:r.reduce((a,x)=>a+(Number(x.inspectedCount)||0),0),defects:r.reduce((a,x)=>a+(Number(x.total)||0),0)};return s;}
async function applyQueued(s){if(!s)return s;const q=(await getQueue()).filter(x=>x.username===String(s.user.username));for(const item of q){if(item.action==='saveReport'){const d=item.payload,old=(s.reports||[]).find(x=>String(x.id)===String(d.id));const base=s.base||{},ins=(base.inspectors||[]).find(x=>String(x.code)===String(d.inspectorCode||s.user.inspectorCode));const defects={...(old?.defects||{}),...(d.defects||{})};const total=Object.values(defects).reduce((a,v)=>a+(Number(v)||0),0),inspected=Number(d.inspectedCount)||0;const row={...(old||{}),id:d.id,owner:old?.owner||s.user.username,inspectorCode:old?.inspectorCode||s.user.inspectorCode||d.inspectorCode,inspectorName:old?.inspectorName||ins?.title||'',date:d.date,dateISO:jalaliToISO(d.date),shift:d.shift,line:d.line,customer:d.customer,product:d.product,operators:d.operators||{},inspectedCount:inspected,defects,total,percentage:inspected?total/inspected*100:0,createdAt:old?.createdAt||new Date().toISOString(),updatedAt:new Date().toISOString(),_pending:true};s.reports=s.reports||[];const at=s.reports.findIndex(x=>String(x.id)===String(d.id));if(at>=0)s.reports[at]=row;else s.reports.unshift(row);}else if(item.action==='deleteReport'){const at=(s.reports||[]).findIndex(x=>String(x.id)===String(item.payload.id));if(at>=0){const [r]=s.reports.splice(at,1);if(s.user.role==='admin'){s.archived=s.archived||[];s.archived.unshift({...r,deletedAt:new Date().toISOString(),_pending:true});}}}}return recalc(s);}
async function enqueue(action,payload,username){const item={id:uuid(),action,payload,username:String(username||activeSnapshotUser),createdAt:Date.now()};await put(STORES.queue,item);return item;}
async function localSave(d){const s=await getSnapshot();if(!s||!s.user)throw new Error('برای ثبت آفلاین، ابتدا یک بار با اینترنت وارد برنامه شوید.');if(s.user.role==='admin'&&!d.id)throw new Error('مدیر امکان ایجاد گزارش جدید ندارد.');d={...d,id:d.id||uuid()};await enqueue('saveReport',d,s.user.username);const next=await applyQueued(s);await cacheSnapshot(next);return{queued:true,id:d.id};}
async function localDelete(id){const s=await getSnapshot();if(!s||!s.user)throw new Error('اطلاعات محلی کاربر در دسترس نیست.');const row=(s.reports||[]).find(x=>String(x.id)===String(id));if(!row)throw new Error('گزارش در اطلاعات ذخیره‌شده این دستگاه پیدا نشد.');if(s.user.role!=='admin'&&row.owner!==s.user.username)throw new Error('اجازه حذف این گزارش را ندارید.');await enqueue('deleteReport',{id},s.user.username);const next=await applyQueued(s);await cacheSnapshot(next);return{queued:true,id};}
async function call(fn,...args){if(fn==='getAppDataV2_20261207'){if(navigator.onLine&&sessionToken){try{const s=await remoteCall(fn,...args);await cacheSnapshot(s);return applyQueued(s);}catch(e){if(e.remote)throw e;}}const s=await getSnapshot();if(!s)throw new Error('هنوز اطلاعاتی برای استفاده آفلاین روی این دستگاه ذخیره نشده است.');return applyQueued(s);}
 if(fn==='saveReport'){if(!sessionToken||!navigator.onLine)return localSave(args[1]);try{const result=await remoteCall(fn,...args);return result;}catch(e){if(e.remote)throw e;return localSave(args[1]);}}
 if(fn==='deleteReport'){if(!sessionToken||!navigator.onLine)return localDelete(args[1]);try{return await remoteCall(fn,...args);}catch(e){if(e.remote)throw e;return localDelete(args[1]);}}
 return remoteCall(fn,...args);
}
async function rememberOfflineAccess(username,password,snapshot){if(!snapshot||!snapshot.user)return;activeSnapshotUser=String(username);const salt=uuid()+uuid(),verifier=await derive(password,salt);await put(STORES.credentials,{username:String(username),salt,verifier,user:snapshot.user,updatedAt:Date.now()});await cacheSnapshot(snapshot);const users=await get(STORES.meta,'loginUsers')||[];if(!users.some(x=>x.username===username)){users.push({username,displayName:snapshot.user.displayName||username});await put(STORES.meta,users,'loginUsers');}}
async function offlineLogin(username,password){const c=await get(STORES.credentials,String(username));if(!c)return null;const v=await derive(password,c.salt);if(v!==c.verifier)throw new Error('نام کاربری یا رمز عبور صحیح نیست.');const snapshot=await getSnapshot();if(!snapshot||!snapshot.user||snapshot.user.username!==String(username))throw new Error('نسخه محلی اطلاعات این کاربر موجود نیست.');activeSnapshotUser=String(username);await cacheSnapshot(snapshot);return{user:c.user,snapshot};}
async function syncPending(token){if(!navigator.onLine||!token)return{sent:0,pending:(await getQueue()).length};let sent=0;for(const item of (await getQueue()).filter(x=>x.username===activeSnapshotUser)){try{if(item.action==='saveReport')await remoteCall('saveReport',token,item.payload);else if(item.action==='deleteReport')await remoteCall('deleteReport',token,item.payload.id);await del(STORES.queue,item.id);sent++;}catch(e){if(e.remote)throw e;break;}}updateStatus();return{sent,pending:(await getQueue()).length};}
async function loginUsers(){try{const users=await remoteCall('listLoginUsers');await put(STORES.meta,users,'loginUsers');return users;}catch(e){const users=await get(STORES.meta,'loginUsers');if(users&&users.length)return users;throw e;}}
function setToken(t){sessionToken=t||'';}function setActiveUser(username){activeSnapshotUser=String(username||'');}
async function updateStatus(){const el=document.getElementById('pwaStatus');if(!el)return;const n=(await getQueue().catch(()=>[])).length,needLogin=!!(navigator.onLine&&n&&!sessionToken),btn=document.getElementById('syncLoginBtn');if(btn)btn.classList.toggle('hidden',!needLogin);el.className='pill '+(!navigator.onLine?'offline':n?'pending':'online');el.textContent=!navigator.onLine?'آفلاین'+(n?' • '+n+' معوق':''):needLogin?'آنلاین • ورود مجدد برای همگام‌سازی':n?'آنلاین • '+n+' معوق':'آنلاین • همگام';el.title=n+' عملیات در صف همگام‌سازی';}
async function install(){if(!installPrompt)return false;installPrompt.prompt();const r=await installPrompt.userChoice;installPrompt=null;const b=document.getElementById('installPwaBtn');if(b)b.classList.add('hidden');return r.outcome==='accepted';}
window.addEventListener('beforeinstallprompt',e=>{e.preventDefault();installPrompt=e;const b=document.getElementById('installPwaBtn');if(b)b.classList.remove('hidden');});
window.addEventListener('online',()=>{updateStatus();if(sessionToken)syncPending(sessionToken).then(()=>window.refresh&&window.refresh()).catch(e=>console.warn('Sync pending failed',e));});
window.addEventListener('offline',updateStatus);
window.addEventListener('load',updateStatus);
window.PWA={call,remoteCall,setToken,setActiveUser,cacheSnapshot,getSnapshot,rememberOfflineAccess,offlineLogin,syncPending,updateStatus,loginUsers,install};
})();
