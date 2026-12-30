/* Special Inspector Reports PWA runtime. Local data stays on this device. */
(()=>{
'use strict';
const DB_NAME='special-inspector-reports',DB_VERSION=2;
const STORES={meta:'meta',credentials:'credentials',queue:'queue',moduleSnapshots:'moduleSnapshots',moduleQueue:'moduleQueue'};
let dbPromise=null,sessionToken='',installPrompt=null,activeSnapshotUser='';
const API_URL=(window.APP_CONFIG&&window.APP_CONFIG.GAS_API_URL)||'';

// IndexedDB helpers: all stores use explicit keys.
function openDB(){
 if(dbPromise)return dbPromise;
 dbPromise=new Promise((resolve,reject)=>{
  const request=indexedDB.open(DB_NAME,DB_VERSION);
  request.onupgradeneeded=()=>{
   const db=request.result;
   Object.values(STORES).forEach(name=>{if(!db.objectStoreNames.contains(name))db.createObjectStore(name);});
  };
  request.onsuccess=()=>resolve(request.result);
  request.onerror=()=>{dbPromise=null;reject(request.error||new Error('باز کردن حافظه محلی ناموفق بود.'));};
  request.onblocked=()=>{dbPromise=null;reject(new Error('حافظه محلی برنامه در برگه دیگری در حال به‌روزرسانی است.'));};
 });
 return dbPromise;
}
function recordKey(value,key){
 const k=key!==undefined&&key!==null?key:(value&& (value.id||value.username));
 if(k===undefined||k===null||k==='')throw new Error('کلید ذخیره‌سازی محلی مشخص نیست.');
 return k;
}
async function put(store,value,key){
 const db=await openDB();
 return new Promise((resolve,reject)=>{
  const tx=db.transaction(store,'readwrite');
  const req=tx.objectStore(store).put(value,recordKey(value,key));
  req.onsuccess=()=>resolve(req.result);
  req.onerror=()=>reject(req.error||new Error('ذخیره اطلاعات محلی ناموفق بود.'));
  tx.onabort=()=>reject(tx.error||new Error('تراکنش ذخیره‌سازی محلی لغو شد.'));
 });
}
async function get(store,key){
 const db=await openDB();
 return new Promise((resolve,reject)=>{
  const req=db.transaction(store,'readonly').objectStore(store).get(key);
  req.onsuccess=()=>resolve(req.result);
  req.onerror=()=>reject(req.error||new Error('خواندن اطلاعات محلی ناموفق بود.'));
 });
}
async function all(store){
 const db=await openDB();
 return new Promise((resolve,reject)=>{
  const req=db.transaction(store,'readonly').objectStore(store).getAll();
  req.onsuccess=()=>resolve(req.result||[]);
  req.onerror=()=>reject(req.error||new Error('خواندن فهرست محلی ناموفق بود.'));
 });
}
async function del(store,key){
 const db=await openDB();
 return new Promise((resolve,reject)=>{
  const tx=db.transaction(store,'readwrite');
  const req=tx.objectStore(store).delete(key);
  req.onsuccess=()=>resolve(true);
  req.onerror=()=>reject(req.error||new Error('حذف اطلاعات محلی ناموفق بود.'));
  tx.onabort=()=>reject(tx.error||new Error('تراکنش حذف محلی لغو شد.'));
 });
}
function uuid(){
 if(crypto.randomUUID)return crypto.randomUUID();
 return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g,c=>{
  const r=crypto.getRandomValues(new Uint8Array(1))[0]&15;
  return (c==='x'?r:(r&3|8)).toString(16);
 });
}
async function derive(password,salt){
 const bytes=new TextEncoder().encode(String(salt)+'|'+String(password));
 const digest=await crypto.subtle.digest('SHA-256',bytes);
 return Array.from(new Uint8Array(digest),b=>b.toString(16).padStart(2,'0')).join('');
}
async function remoteCall(fn,...args){
 if(!API_URL)throw new TypeError('نشانی API سرویس تنظیم نشده است.');
 const _started=performance.now();let response;
 const controller=typeof AbortController==='function'?new AbortController():null;
 const timeoutId=controller?setTimeout(()=>controller.abort(),45000):null;
 try{
  response=await fetch(API_URL,{
   method:'POST',
   redirect:'follow',
   cache:'no-store',
   headers:{'Content-Type':'text/plain;charset=utf-8'},
   body:JSON.stringify({action:fn,args:args}),
   ...(controller?{signal:controller.signal}:{})
  });
 }catch(error){
  const timedOut=!!(controller&&error&&error.name==='AbortError');
  const e=new Error(timedOut
   ?'مهلت ۴۵ ثانیه‌ای دریافت پاسخ از سرویس به پایان رسید؛ اتصال یا وضعیت Web App را بررسی کنید.'
   :'ارتباط مستقیم با Apps Script برقرار نشد؛ اتصال اینترنت یا نشانی Web App را بررسی کنید.');
  e.cause=error;
  e.timeout=timedOut;
  throw e;
 }finally{
  if(timeoutId!==null)clearTimeout(timeoutId);
 }
 let payload;
 try{payload=await response.json();}
 catch(error){throw new Error('پاسخ API معتبر نیست؛ نسخه Web App را بررسی کنید.');}
 const _clientTotalMs=Math.round(performance.now()-_started);
 if(!response.ok||!payload||payload.ok!==true){
  const e=new Error(payload&&payload.error?payload.error:'درخواست در Apps Script ناموفق بود.');
  e.remote=true;
  throw e;
 }
 const _data=payload.data;
 const _serverTiming=fn==='login'?_data?.appData?._timing:_data?._timing;
 console.info('[SIR performance]',fn,{clientTotalMs:_clientTotalMs,serverTiming:_serverTiming||null});
 return _data;
}
function userSnapshotKey(username){
 const key=String(username||'').trim();
 if(!key)throw new Error('شناسه کاربر برای حافظه آفلاین مشخص نیست.');
 return 'snapshot::'+key;
}
async function cacheSnapshot(snapshot){
 if(!snapshot||!snapshot.user||!snapshot.user.username)return;
 const username=String(snapshot.user.username);
 await put(STORES.meta,snapshot,userSnapshotKey(username));
}
async function getSnapshot(username){
 const target=String(username||activeSnapshotUser||'').trim();
 if(!target)return null;
 const key=userSnapshotKey(target);
 const cached=await get(STORES.meta,key);
 if(cached&&cached.user&&String(cached.user.username)===target)return cached;
 // One-time compatibility read for snapshots created by older app versions.
 const legacy=await get(STORES.meta,'snapshot');
 if(legacy&&legacy.user&&String(legacy.user.username)===target){
  await put(STORES.meta,legacy,key);
  return legacy;
 }
 return null;
}
async function getQueue(){return (await all(STORES.queue)).sort((a,b)=>a.createdAt-b.createdAt);}
function moduleSnapshotKey(username,moduleId){return String(username||'')+'::'+String(moduleId||'');}
async function cacheModuleSnapshot(snapshot){
 if(!snapshot||!snapshot.user||!snapshot.module||!snapshot.module.id)throw new Error('ساختار حافظه ماژول معتبر نیست.');
 await put(STORES.moduleSnapshots,snapshot,moduleSnapshotKey(snapshot.user.username,snapshot.module.id));
 return snapshot;
}
async function getModuleSnapshot(username,moduleId){return get(STORES.moduleSnapshots,moduleSnapshotKey(username,moduleId));}
async function cacheModuleRegistry(registry,username){const key='moduleRegistry::'+String(username||activeSnapshotUser);await put(STORES.meta,registry||[],key);return registry||[];}
async function getModuleRegistry(username){const key='moduleRegistry::'+String(username||activeSnapshotUser);return (await get(STORES.meta,key))||[];}
async function getModuleQueue(){return (await all(STORES.moduleQueue)).sort((a,b)=>a.createdAt-b.createdAt);}
async function queueModuleAction(action,moduleId,payload,localId,username){
 const item={id:uuid(),action,moduleId:String(moduleId),payload,localId:localId||'',username:String(username||activeSnapshotUser),createdAt:Date.now()};
 await put(STORES.moduleQueue,item);return item;
}
async function recalcModuleSnapshot(snapshot){
 const rows=snapshot.reports||[];
 snapshot.stats={records:rows.length,quantity:rows.reduce((a,r)=>a+(Number(r.quantity)||0),0),totalWeight:rows.reduce((a,r)=>a+(Number(r.totalWeight)||0),0)};
 return snapshot;
}
async function localModuleSave(moduleId,record){
 const username=String(activeSnapshotUser||''),snapshot=await getModuleSnapshot(username,moduleId);
 if(!snapshot)throw new Error('اطلاعات آفلاین این ماژول روی این دستگاه ذخیره نشده است.');
 const grants=snapshot.grants||[],id=String(record.id||'');
 const existing=(snapshot.reports||[]).find(r=>String(r.id)===id);
 if(id){
  if(!existing)throw new Error('گزارش برای ویرایش آفلاین در حافظه محلی پیدا نشد.');
  if(existing.owner!==username&&!grants.includes('edit-any'))throw new Error('اجازه ویرایش این گزارش را ندارید.');
  if(existing.owner===username&&!grants.includes('edit-own')&&!grants.includes('edit-any'))throw new Error('مجوز ویرایش گزارش‌های خود را ندارید.');
 }else if(!grants.includes('entry'))throw new Error('مجوز ثبت گزارش ندارید.');
 const localId=id||('local-'+uuid()),clientMutationId=existing?._clientMutationId||record.clientMutationId||uuid();
 const serverId=id&&!id.startsWith('local-')?id:'';
 const payload={...record,id:serverId,clientMutationId};
 const row={...(existing||{}),...record,id:localId,owner:existing?.owner||username,createdAt:existing?.createdAt||new Date().toISOString(),updatedAt:new Date().toISOString(),_pending:true,_clientMutationId:clientMutationId};
 snapshot.reports=snapshot.reports||[];
 const at=snapshot.reports.findIndex(r=>String(r.id)===localId);
 if(at>=0)snapshot.reports[at]=row;else snapshot.reports.unshift(row);
 await recalcModuleSnapshot(snapshot);await cacheModuleSnapshot(snapshot);
 const queue=await getModuleQueue();
 const prior=queue.find(q=>q.username===username&&q.moduleId===String(moduleId)&&q.action==='saveModuleRecord'&&q.localId===localId);
 if(prior){prior.payload=payload;prior.createdAt=Date.now();await put(STORES.moduleQueue,prior);}
 else await queueModuleAction('saveModuleRecord',moduleId,payload,localId,username);
 updateStatus();return{queued:true,id:localId,clientMutationId};
}
async function localModuleDelete(moduleId,recordId){
 const username=String(activeSnapshotUser||''),snapshot=await getModuleSnapshot(username,moduleId);
 if(!snapshot)throw new Error('اطلاعات آفلاین این ماژول در دسترس نیست.');
 const grants=snapshot.grants||[],rows=snapshot.reports||[],at=rows.findIndex(r=>String(r.id)===String(recordId));
 if(at<0)throw new Error('گزارش در حافظه محلی پیدا نشد.');
 const row=rows[at];
 if(row.owner!==username&&!grants.includes('edit-any'))throw new Error('اجازه بایگانی این گزارش را ندارید.');
 if(row.owner===username&&!grants.includes('edit-own')&&!grants.includes('edit-any'))throw new Error('مجوز بایگانی گزارش ندارید.');
 const queue=await getModuleQueue();
 const pendingCreate=queue.find(q=>q.username===username&&q.moduleId===String(moduleId)&&q.action==='saveModuleRecord'&&q.localId===String(recordId)&&!q.payload.id);
 if(pendingCreate){pendingCreate.deleteAfterSync=true;await put(STORES.moduleQueue,pendingCreate);}
 else await queueModuleAction('deleteModuleRecord',moduleId,{id:String(recordId)},String(recordId),username);
 snapshot.reports.splice(at,1);
 if(snapshot.archived&&snapshot.user?.role==='admin')snapshot.archived.unshift({...row,deletedAt:new Date().toISOString(),_pending:true});
 await recalcModuleSnapshot(snapshot);await cacheModuleSnapshot(snapshot);updateStatus();
 return{queued:true,id:String(recordId)};
}


function jalaliToISO(value){const m=String(value||'').match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);if(!m)return '';const jy=+m[1],jm=+m[2],jd=+m[3],fmt=new Intl.DateTimeFormat('en-US-u-ca-persian-nu-latn',{timeZone:'UTC',year:'numeric',month:'numeric',day:'numeric'});const start=Date.UTC(jy+621,2,19),end=Date.UTC(jy+622,3,2);for(let t=start;t<=end;t+=86400000){const d=new Date(t),p={};fmt.formatToParts(d).forEach(x=>{if(['year','month','day'].includes(x.type))p[x.type]=+x.value;});if(p.year===jy&&p.month===jm&&p.day===jd)return d.toISOString().slice(0,10);}return '';}
function recalc(s){const r=s.reports||[];s.stats={count:r.length,inspected:r.reduce((a,x)=>a+(Number(x.inspectedCount)||0),0),defects:r.reduce((a,x)=>a+(Number(x.total)||0),0)};return s;}
async function applyQueued(s){if(!s)return s;const q=(await getQueue()).filter(x=>x.username===String(s.user.username));for(const item of q){if(item.action==='saveReport'){const d=item.payload,old=(s.reports||[]).find(x=>String(x.id)===String(d.id));const base=s.base||{},ins=(base.inspectors||[]).find(x=>String(x.code)===String(d.inspectorCode||s.user.inspectorCode));const defects={...(old?.defects||{}),...(d.defects||{})};const total=Object.values(defects).reduce((a,v)=>a+(Number(v)||0),0),inspected=Number(d.inspectedCount)||0;const row={...(old||{}),id:d.id,owner:old?.owner||s.user.username,inspectorCode:old?.inspectorCode||s.user.inspectorCode||d.inspectorCode,inspectorName:old?.inspectorName||ins?.title||'',date:d.date,dateISO:jalaliToISO(d.date),shift:d.shift,line:d.line,customer:d.customer,product:d.product,operators:d.operators||{},inspectedCount:inspected,defects,total,percentage:inspected?total/inspected*100:0,createdAt:old?.createdAt||new Date().toISOString(),updatedAt:new Date().toISOString(),_pending:true};s.reports=s.reports||[];const at=s.reports.findIndex(x=>String(x.id)===String(d.id));if(at>=0)s.reports[at]=row;else s.reports.unshift(row);}else if(item.action==='deleteReport'){const at=(s.reports||[]).findIndex(x=>String(x.id)===String(item.payload.id));if(at>=0){const [r]=s.reports.splice(at,1);if(s.user.role==='admin'){s.archived=s.archived||[];s.archived.unshift({...r,deletedAt:new Date().toISOString(),_pending:true});}}}}return recalc(s);}
async function enqueue(action,payload,username){const item={id:uuid(),action,payload,username:String(username||activeSnapshotUser),createdAt:Date.now()};await put(STORES.queue,item);return item;}
async function localSave(d){const s=await getSnapshot(activeSnapshotUser);if(!s||!s.user||String(s.user.username)!==String(activeSnapshotUser))throw new Error('اطلاعات آفلاین حساب فعال روی این دستگاه موجود نیست.');if(s.user.role==='admin'&&!d.id)throw new Error('مدیر امکان ایجاد گزارش جدید ندارد.');d={...d,id:d.id||uuid()};await enqueue('saveReport',d,s.user.username);const next=await applyQueued(s);await cacheSnapshot(next);return{queued:true,id:d.id};}
async function localDelete(id){const s=await getSnapshot(activeSnapshotUser);if(!s||!s.user||String(s.user.username)!==String(activeSnapshotUser))throw new Error('اطلاعات محلی کاربر در دسترس نیست.');const row=(s.reports||[]).find(x=>String(x.id)===String(id));if(!row)throw new Error('گزارش در اطلاعات ذخیره‌شده این دستگاه پیدا نشد.');if(s.user.role!=='admin'&&row.owner!==s.user.username)throw new Error('اجازه حذف این گزارش را ندارید.');await enqueue('deleteReport',{id},s.user.username);const next=await applyQueued(s);await cacheSnapshot(next);return{queued:true,id};}
async function call(fn,...args){if(fn==='getAppDataV2_20261207'){if(navigator.onLine&&sessionToken){try{const s=await remoteCall(fn,...args);await cacheSnapshot(s);return applyQueued(s);}catch(e){if(e.remote)throw e;}}const s=await getSnapshot(activeSnapshotUser);if(!s)throw new Error('هنوز اطلاعاتی برای استفاده آفلاین این کاربر روی این دستگاه ذخیره نشده است.');return applyQueued(s);}
 if(fn==='saveReport'){if(!sessionToken||!navigator.onLine)return localSave(args[1]);try{const result=await remoteCall(fn,...args);return result;}catch(e){if(e.remote)throw e;return localSave(args[1]);}}
 if(fn==='deleteReport'){if(!sessionToken||!navigator.onLine)return localDelete(args[1]);try{return await remoteCall(fn,...args);}catch(e){if(e.remote)throw e;return localDelete(args[1]);}}
 return remoteCall(fn,...args);
}
async function rememberOfflineAccess(username,password,snapshot){if(!snapshot||!snapshot.user)return;activeSnapshotUser=String(username);const salt=uuid()+uuid(),verifier=await derive(password,salt);await put(STORES.credentials,{username:String(username),salt,verifier,user:snapshot.user,updatedAt:Date.now()});await cacheSnapshot(snapshot);const users=await get(STORES.meta,'loginUsers')||[];if(!users.some(x=>x.username===username)){users.push({username,displayName:snapshot.user.displayName||username});await put(STORES.meta,users,'loginUsers');}}
async function offlineLogin(username,password){const c=await get(STORES.credentials,String(username));if(!c)return null;const v=await derive(password,c.salt);if(v!==c.verifier)throw new Error('نام کاربری یا رمز عبور صحیح نیست.');const snapshot=await getSnapshot(username);if(!snapshot||!snapshot.user||String(snapshot.user.username)!==String(username))throw new Error('نسخه محلی اطلاعات این کاربر موجود نیست.');activeSnapshotUser=String(username);await cacheSnapshot(snapshot);return{user:c.user,snapshot};}
async function syncPending(token){
 if(!navigator.onLine||!token)return{sent:0,pending:(await getQueue()).length+(await getModuleQueue()).length};
 let sent=0;
 for(const item of (await getQueue()).filter(x=>x.username===activeSnapshotUser)){
  try{if(item.action==='saveReport')await remoteCall('saveReport',token,item.payload);else if(item.action==='deleteReport')await remoteCall('deleteReport',token,item.payload.id);await del(STORES.queue,item.id);sent++;}
  catch(e){if(e.remote)throw e;break;}
 }
 for(const item of (await getModuleQueue()).filter(x=>x.username===activeSnapshotUser)){
  try{
   if(item.action==='saveModuleRecord'){
    const result=await remoteCall('saveModuleRecord',token,item.moduleId,item.payload);
    const snap=await getModuleSnapshot(item.username,item.moduleId);
    if(snap){
     const rows=snap.reports||[],at=rows.findIndex(r=>String(r.id)===String(item.localId));
     if(at>=0){rows[at].id=String(result.id||rows[at].id);rows[at]._pending=false;delete rows[at]._clientMutationId;}
     await recalcModuleSnapshot(snap);await cacheModuleSnapshot(snap);
    }
    if(item.deleteAfterSync)await remoteCall('deleteModuleRecord',token,item.moduleId,String(result.id||''));
   }else if(item.action==='deleteModuleRecord'){
    await remoteCall('deleteModuleRecord',token,item.moduleId,item.payload.id);
   }
   await del(STORES.moduleQueue,item.id);sent++;
  }catch(e){if(e.remote)throw e;break;}
 }
 updateStatus();return{sent,pending:(await getQueue()).length+(await getModuleQueue()).length};
}
async function loginUsers(){try{const users=await remoteCall('listLoginUsers');await put(STORES.meta,users,'loginUsers');return users;}catch(e){const users=await get(STORES.meta,'loginUsers');if(users&&users.length)return users;throw e;}}
function setToken(t){sessionToken=t||'';}function setActiveUser(username){activeSnapshotUser=String(username||'');}
async function updateStatus(){const el=document.getElementById('pwaStatus');if(!el)return;const n=(await getQueue().catch(()=>[])).length+(await getModuleQueue().catch(()=>[])).length,needLogin=!!(navigator.onLine&&n&&!sessionToken),btn=document.getElementById('syncLoginBtn');if(btn)btn.classList.toggle('hidden',!needLogin);el.className='pill '+(!navigator.onLine?'offline':n?'pending':'online');el.textContent=!navigator.onLine?'آفلاین'+(n?' • '+n+' معوق':''):needLogin?'آنلاین • ورود مجدد برای همگام‌سازی':n?'آنلاین • '+n+' معوق':'آنلاین • همگام';el.title=n+' عملیات در صف همگام‌سازی';}
function appIsInstalled(){return window.matchMedia('(display-mode: standalone)').matches||window.matchMedia('(display-mode: fullscreen)').matches||navigator.standalone===true;}
function showInstallButton(){['installAndroidBtn','installWindowsBtn'].forEach(id=>{const b=document.getElementById(id);if(b)b.classList.remove('hidden');});}
async function install(platform){if(appIsInstalled()){alert('این برنامه قبلاً به‌صورت اپلیکیشن نصب شده است.');showInstallButton();return false;}if(installPrompt){const promptEvent=installPrompt;installPrompt=null;await promptEvent.prompt();const choice=await promptEvent.userChoice;if(choice.outcome==='accepted')showInstallButton();return choice.outcome==='accepted';}
if(platform==='android'){alert('برای نصب روی اندروید: این صفحه را با Chrome باز کنید، منوی سه‌نقطه را بزنید و گزینه «Install app / نصب برنامه» یا «Add to Home screen / افزودن به صفحه اصلی» را انتخاب کنید.');}
else{alert('برای نصب روی ویندوز: در Chrome یا Edge منوی مرورگر را باز کنید و گزینه «Install page as app» یا «Apps > Install this site as an app» را انتخاب کنید.');}
return false;}
window.installPwa=install;
window.addEventListener('beforeinstallprompt',e=>{e.preventDefault();installPrompt=e;showInstallButton();});
window.addEventListener('appinstalled',()=>{installPrompt=null;const b=document.getElementById('installPwaBtn');if(b)b.classList.add('hidden');});
window.addEventListener('online',()=>{updateStatus();if(sessionToken)syncPending(sessionToken).then(()=>window.refresh&&window.refresh()).catch(e=>console.warn('Sync pending failed',e));});
window.addEventListener('offline',updateStatus);
window.addEventListener('load',()=>{updateStatus();showInstallButton();});
window.PWA={call,remoteCall,setToken,setActiveUser,cacheSnapshot,getSnapshot,cacheModuleSnapshot,getModuleSnapshot,cacheModuleRegistry,getModuleRegistry,getModuleQueue,localModuleSave,localModuleDelete,rememberOfflineAccess,offlineLogin,syncPending,updateStatus,loginUsers,install};
})();
