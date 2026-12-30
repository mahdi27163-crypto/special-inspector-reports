/* Waste modules use the existing application shell and server-side grants. */
(()=>{
'use strict';
let modules=[],active='special-inspector',state=null,nav=null,originalNav='',root=null,selector=null,busy=false;
const $=id=>document.getElementById(id), online=()=>navigator.onLine&&!!token;
const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const fa=v=>String(v??'').replace(/[0-9]/g,d=>'۰۱۲۳۴۵۶۷۸۹'[+d]);
const has=k=>(state?.grants||[]).includes(k),isAdmin=()=>['admin','administrator','ادمین','مدیر','مدیر سامانه','مدیرکل','مدیر کل'].includes(String(state?.user?.role||data?.user?.role||'').trim().toLowerCase());
function ensure(){
 if(!nav){nav=document.querySelector('.nav');if(!nav)return;originalNav=nav.innerHTML;}
 if(!root){root=document.createElement('div');root.id='modulePageRoot';const foot=document.querySelector('.footer-note');(foot?.parentNode||document.querySelector('.main')).insertBefore(root,foot||null);}
 if(!selector){const meta=document.querySelector('.topbar-meta');if(meta){const w=document.createElement('div');w.id='moduleSelectorWrap';w.className='module-selector-wrap hidden';w.innerHTML='<label for="moduleSelector">بخش فعال</label><select id="moduleSelector"></select>';meta.appendChild(w);selector=w.querySelector('select');selector.addEventListener('change',()=>switchTo(selector.value));}}
 if(!document.getElementById('moduleUiStyle')){const st=document.createElement('style');st.id='moduleUiStyle';st.textContent='.module-selector-wrap{display:flex;align-items:center;gap:7px;background:#eef4fb;border:1px solid #d5e0ed;border-radius:12px;padding:6px 9px}.module-selector-wrap label{font-size:11px;color:#52647a;white-space:nowrap;font-weight:700}.module-selector-wrap select{border:0;background:transparent;color:#13294b;font:inherit;font-size:12px;font-weight:800;min-width:0;max-width:230px}.module-page{display:none}.module-page.active{display:block}.module-grid,.module-form-grid,.module-base-grid,.module-cause-grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px}.module-stat,.module-cause{background:#fff;border:1px solid #dce5ef;border-radius:14px;padding:13px}.module-stat small{display:block;color:#63748a;font-size:12px}.module-stat strong{display:block;color:#142d50;font-size:24px;margin-top:6px}.module-form-grid input,.module-form-grid select,.module-form-grid textarea,.module-base-grid textarea{width:100%;box-sizing:border-box}.module-base-grid textarea{min-height:145px;direction:rtl}.module-cause label{display:block;font-size:12px;font-weight:700;margin-bottom:6px}.module-cause input{width:100%;box-sizing:border-box}.module-actions{display:flex;gap:8px;flex-wrap:wrap;margin-top:15px}.module-alert{padding:10px 12px;border-radius:10px;background:#edf4fb;color:#23486c;margin:10px 0;font-size:13px}.module-alert.error{background:#fff0ee;color:#a52c22}.module-alert.success{background:#eaf7ef;color:#17633c}.module-table{width:100%;border-collapse:collapse;min-width:750px}.module-table th,.module-table td{padding:9px;border-bottom:1px solid #e4eaf1;text-align:center;white-space:nowrap;font-size:12px}.module-table th{background:#eef3f8;color:#30465f}.module-empty{text-align:center;padding:22px;color:#738198}.module-nav-note{padding:10px;color:#9bb0c9;font-size:11px}@media(max-width:760px){.module-selector-wrap{width:100%;justify-content:space-between}.module-selector-wrap select{max-width:65%}.module-grid{grid-template-columns:repeat(2,minmax(0,1fr))}.module-form-grid,.module-base-grid,.module-cause-grid{grid-template-columns:1fr 1fr}}@media(max-width:420px){.module-form-grid,.module-base-grid,.module-cause-grid{grid-template-columns:1fr}}';document.head.appendChild(st);}
}
function alertBox(id,msg,kind){const e=$(id);if(e){e.textContent=msg||'';e.className='module-alert'+(kind?' '+kind:'');e.hidden=!msg;}}
function visiblePages(){const p=[];if(has('entry'))p.push(['entry','✚','ثبت گزارش']);if(has('history')||has('reports'))p.push(['history','▤','سوابق']);if(has('reports'))p.push(['reports','▥','گزارش‌ها']);if(has('dashboard'))p.push(['dashboard','▦','داشبورد']);if(has('base-data'))p.push(['base','◫','اطلاعات پایه']);if(isAdmin()&&has('archive'))p.push(['archive','▣','بایگانی']);return p;}
function renderNav(activePage){nav.innerHTML=visiblePages().map(p=>'<button type="button" data-page="'+p[0]+'" class="'+(p[0]===activePage?'active':'')+'" onclick="ModuleUI.go(\''+p[0]+'\')"><span class="ico">'+p[1]+'</span><span class="nav-text">'+p[2]+'</span></button>').join('')+'<div class="module-nav-note">دسترسی بر اساس مجوزهای مدیر سیستم</div>';}
function buildPages(){
 const html=[
 '<section class="module-page active" id="mw-page-entry"><div class="hero"><h2>ثبت گزارش ضایعات</h2><p>ثبت اپراتور، ایستگاه، محصول، تعداد و وزن علل ضایعات</p></div><div class="panel"><div class="panel-head"><div><h2 id="mw-form-title">اطلاعات گزارش</h2><p>فهرست‌های مشترک سامانه مبنای انتخاب هستند.</p></div><span class="pill" id="mw-mode">گزارش جدید</span></div><input id="mw-id" type="hidden"><div id="mw-form-alert" class="module-alert" hidden></div><div id="mw-fields" class="module-form-grid"></div><div class="section-title">وزن علل ضایعات (گرم)</div><div id="mw-causes" class="module-cause-grid"></div><div class="module-actions"><button class="btn" id="mw-save" onclick="ModuleUI.save()">ذخیره گزارش</button><button class="btn soft" onclick="ModuleUI.clearForm()">گزارش جدید</button></div></div></section>',
 '<section class="module-page" id="mw-page-history"><div class="hero"><h2>سوابق ثبت گزارش‌ها</h2><p>سوابق شخصی یا مشترک طبق مجوز</p></div><div class="panel"><div class="panel-head"><h2>فهرست گزارش‌ها</h2><button class="btn soft small" onclick="ModuleUI.loadRecords(false)">به‌روزرسانی</button></div><div id="mw-history-alert" class="module-alert" hidden></div><div class="table-wrap"><table class="module-table"><thead><tr><th>تاریخ</th><th>شیفت</th><th>اپراتور</th><th>ایستگاه</th><th>دستگاه</th><th>قطعه</th><th>محصول</th><th>تعداد</th><th>وزن کل</th><th>ثبت‌کننده</th><th>عملیات</th></tr></thead><tbody id="mw-history"></tbody></table></div></div></section>',
 '<section class="module-page" id="mw-page-reports"><div class="hero"><h2>گزارش‌های ضایعات</h2><p>فهرست و جمع‌بندی گزارش‌های مجاز</p></div><div id="mw-report-stats" class="module-grid"></div><div class="panel"><div class="table-wrap"><table class="module-table"><thead><tr><th>تاریخ</th><th>اپراتور</th><th>ایستگاه</th><th>محصول</th><th>تعداد</th><th>وزن کل</th><th>ثبت‌کننده</th></tr></thead><tbody id="mw-reports"></tbody></table></div></div></section>',
 '<section class="module-page" id="mw-page-dashboard"><div class="hero"><h2>داشبورد ضایعات</h2><p>شاخص‌های کلیدی ماژول</p></div><div id="mw-dashboard" class="module-grid"></div><div class="panel"><h3>آخرین گزارش‌ها</h3><div id="mw-latest" class="table-wrap"></div></div></section>',
 '<section class="module-page" id="mw-page-base"><div class="hero"><h2>اطلاعات پایه مشترک</h2><p>فهرست‌های تکمیلی مشترک تمام ماژول‌های ضایعات</p></div><div class="panel"><div id="mw-base-alert" class="module-alert" hidden></div><div class="module-base-grid"><div class="field"><label>ایستگاه‌ها</label><textarea id="mw-stations" placeholder="هر مقدار در یک سطر"></textarea></div><div class="field"><label>قطعه / شبکه</label><textarea id="mw-parts" placeholder="هر مقدار در یک سطر"></textarea></div><div class="field"><label>علل ضایعات</label><textarea id="mw-cause-list" placeholder="هر مقدار در یک سطر"></textarea></div></div><div class="module-actions"><button class="btn" onclick="ModuleUI.saveBase()">ذخیره فهرست‌های مشترک</button><button class="btn soft" onclick="ModuleUI.loadBase()">بازخوانی</button></div></div></section>',
 '<section class="module-page" id="mw-page-archive"><div class="hero"><h2>بایگانی ضایعات</h2><p>بازیابی گزارش‌های بایگانی‌شده توسط مدیر مجاز</p></div><div class="panel"><div class="table-wrap"><table class="module-table"><thead><tr><th>تاریخ</th><th>اپراتور</th><th>ایستگاه</th><th>محصول</th><th>تعداد</th><th>وزن کل</th><th>ثبت‌کننده</th><th>عملیات</th></tr></thead><tbody id="mw-archive"></tbody></table></div></div></section>'
 ].join('');
 root.innerHTML=html;
}
function drawSwitcher(){if(!selector)return;const a=modules.filter(m=>m.enabled&&m.available);if(!a.some(m=>m.id!=='special-inspector')){selector.parentElement.classList.add('hidden');return;}if(!a.some(m=>m.id==='special-inspector'))a.unshift({id:'special-inspector',title:'گزارش بازرسان ویژه'});selector.parentElement.classList.remove('hidden');selector.innerHTML=a.map(m=>'<option value="'+esc(m.id)+'">'+esc(m.title)+'</option>').join('');selector.value=active;}
async function refresh(){ensure();try{if(online()){const r=await call('getModuleRegistry',token);modules=r.modules||[];await PWA.cacheModuleRegistry(modules,data?.user?.username);}else{modules=await PWA.getModuleRegistry(data?.user?.username);}drawSwitcher();}catch(e){console.warn('Module registry:',e);}}
async function switchTo(id){
 if(id===active)return;const m=modules.find(x=>x.id===id&&x.enabled&&x.available);if(!m){alert('ماژول فعال نیست یا مجوز دسترسی آن ثبت نشده است.');drawSwitcher();return;}
 if(id==='special-inspector'){active=id;state=null;root.innerHTML='';nav.innerHTML=originalNav;selector.value=id;await window.refresh();await refresh();return;}
 try{const r=online()?await call('getModuleAppData',token,id):await PWA.getModuleSnapshot(data?.user?.username,id);if(!r||r.apiVersion!=='waste-v1'||!Array.isArray(r.grants))throw new Error('برای استفاده آفلاین، ابتدا این ماژول را هنگام اتصال اینترنت باز کنید.');if(online())await PWA.cacheModuleSnapshot(r);active=id;state=r;document.querySelectorAll('.main > .page').forEach(p=>p.classList.remove('active'));renderNav('entry');buildPages();selector.value=id;go(visiblePages()[0]?.[0]||'entry');}
 catch(e){alert(e.message||'بارگذاری ماژول ناموفق بود.');selector.value=active;}
}
function go(name){if(!visiblePages().some(p=>p[0]===name))return;root.querySelectorAll('.module-page').forEach(p=>p.classList.toggle('active',p.id==='mw-page-'+name));nav.querySelectorAll('button[data-page]').forEach(b=>b.classList.toggle('active',b.dataset.page===name));const h={entry:['ثبت گزارش ضایعات','فرم ثبت اطلاعات ضایعات','✚'],history:['سوابق ضایعات','سوابق شخصی یا مشترک','▤'],reports:['گزارش‌های ضایعات','فهرست و جمع‌بندی گزارش‌ها','▥'],dashboard:['داشبورد ضایعات','شاخص‌های کلیدی','▦'],base:['اطلاعات پایه مشترک','فهرست‌های تکمیلی ضایعات','◫'],archive:['بایگانی ضایعات','بازیابی گزارش‌های حذف‌شده','▣']}[name];$('headingTitle').textContent=h[0];$('headingSub').textContent=h[1];$('headingIcon').textContent=h[2];if(name==='entry')renderForm();if(name==='history'||name==='reports')loadRecords(name==='reports');if(name==='dashboard')renderDashboard();if(name==='base')loadBase();if(name==='archive')renderArchive();}
function options(items,selected){return '<option value="">انتخاب کنید</option>'+(items||[]).map(x=>{const v=typeof x==='object'?(x.code??x.value??x.title??''):x,label=typeof x==='object'?(x.code?x.code+' — '+(x.title||''):x.title||x.value||''):x;return '<option value="'+esc(v)+'" '+(String(v)===String(selected)?'selected':'')+'>'+esc(label)+'</option>';}).join('');}
function renderForm(r){
 r=r||{};$('mw-id').value=r.id||'';$('mw-mode').textContent=r.id?'ویرایش گزارش':'گزارش جدید';$('mw-form-title').textContent=r.id?'ویرایش اطلاعات گزارش':'اطلاعات گزارش';const b=state.base||{};
 const f=[['date','تاریخ شمسی','text',r.date||'','', '۱۴۰۵/۰۱/۰۱'],['shift','شیفت کاری','select',r.shift||'',b.shifts],['personCode','کد اپراتور','select',r.personCode||'',b.operators],['station','ایستگاه','select',r.station||'',b.stations],['machine','کد دستگاه','number',r.machine??''],['part','قطعه / شبکه','select',r.part||'',b.parts],['product','محصول','select',r.product||'',b.products],['quantity','تعداد ضایعات','number',r.quantity??''],['notes','توضیحات','textarea',r.notes||'']];
 $('mw-fields').innerHTML=f.map(x=>'<div class="field"><label>'+x[1]+(['date','shift','personCode','station','product','quantity'].includes(x[0])?' *':'')+'</label>'+(x[2]==='select'?'<select id="mw-'+x[0]+'">'+options(x[4],x[3])+'</select>':x[2]==='textarea'?'<textarea id="mw-'+x[0]+'" rows="2">'+esc(x[3])+'</textarea>':'<input id="mw-'+x[0]+'" type="'+x[2]+'" value="'+esc(x[3])+'" '+(x[2]==='number'?'min="0" step="1" inputmode="numeric"':'')+' placeholder="'+esc(x[5]||'')+'">')+'</div>').join('');
 $('mw-causes').innerHTML=(b.causes||[]).map(n=>'<div class="module-cause"><label>'+esc(n)+'</label><input type="number" min="0" step="0.001" inputmode="decimal" data-cause="'+esc(n)+'" value="'+esc(r.weights?.[n]??0)+'"></div>').join('')||'<div class="module-empty">علت ضایعاتی در اطلاعات پایه تعریف نشده است.</div>';alertBox('mw-form-alert','');
}
function clearForm(){renderForm();}
async function save(){
 if(busy)return;
 const v=id=>$('mw-'+id)?.value??'',r={id:$('mw-id').value||'',date:v('date'),shift:v('shift'),personCode:v('personCode'),station:v('station'),machine:v('machine'),part:v('part'),product:v('product'),quantity:v('quantity'),notes:v('notes'),weights:{}};
 document.querySelectorAll('#mw-causes [data-cause]').forEach(e=>r.weights[e.dataset.cause]=e.value);
 const digits=x=>String(x??'').replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d)).replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/٫/g,'.');
 if(!r.date||!r.shift||!r.personCode||!r.station||!r.product||r.quantity===''){alertBox('mw-form-alert','فیلدهای ستاره‌دار را کامل کنید.','error');return;}
 if(!/^\d{4}[/-]\d{1,2}[/-]\d{1,2}$/.test(digits(r.date))||!/^\d+$/.test(digits(r.quantity))||(r.machine!==''&&!/^\d+$/.test(digits(r.machine)))||Object.values(r.weights).some(x=>!Number.isFinite(Number(digits(x)))||Number(digits(x))<0)){alertBox('mw-form-alert','تاریخ، تعداد، کد دستگاه یا وزن واردشده معتبر نیست.','error');return;}
 const b=$('mw-save');busy=true;b.disabled=true;b.textContent='در حال ذخیره...';
 try{
  if(online()){const x=await call('saveModuleRecord',token,active,r);if(!x||!x.saved)throw new Error('پاسخ ذخیره‌سازی معتبر نیست.');alertBox('mw-form-alert','گزارش با موفقیت ذخیره شد.','success');}
  else{await PWA.localModuleSave(active,r);alertBox('mw-form-alert','گزارش در حافظه دستگاه ذخیره شد و پس از اتصال اینترنت همگام می‌شود.','success');}
  renderForm();await reload();
 }catch(e){alertBox('mw-form-alert',e.message||'ذخیره گزارش ناموفق بود.','error');}
 finally{busy=false;b.disabled=false;b.textContent='ذخیره گزارش';}
}
async function reload(){if(online()){state=await call('getModuleAppData',token,active);await PWA.cacheModuleSnapshot(state);}else{const cached=await PWA.getModuleSnapshot(data?.user?.username,active);if(cached)state=cached;}}
async function loadRecords(reportMode){
 const body=$(reportMode?'mw-reports':'mw-history');if(!body)return;body.innerHTML='<tr><td colspan="11">در حال دریافت اطلاعات...</td></tr>';
 try{const rows=online()?await call('listModuleRecords',token,active,{scope:reportMode||has('reports')?'all':'mine'}):(state.reports||[]);state.reports=rows||[];
 if(reportMode){$('mw-report-stats').innerHTML=stats(rows);body.innerHTML=rows.map(r=>'<tr><td>'+esc(r.date)+'</td><td>'+esc(r.personName)+'</td><td>'+esc(r.station)+'</td><td>'+esc(r.product)+'</td><td>'+fa(r.quantity)+'</td><td>'+fa(r.totalWeight)+'</td><td>'+esc(r.owner)+'</td></tr>').join('')||'<tr><td colspan="7" class="module-empty">گزارشی وجود ندارد.</td></tr>';}
 else body.innerHTML=rows.map(r=>'<tr><td>'+esc(r.date)+'</td><td>'+esc(r.shift)+'</td><td>'+esc(r.personName)+'</td><td>'+esc(r.station)+'</td><td>'+esc(r.machine)+'</td><td>'+esc(r.part)+'</td><td>'+esc(r.product)+'</td><td>'+fa(r.quantity)+'</td><td>'+fa(r.totalWeight)+'</td><td>'+esc(r.owner)+'</td><td>'+rowActions(r)+'</td></tr>').join('')||'<tr><td colspan="11" class="module-empty">گزارشی وجود ندارد.</td></tr>';
 }catch(e){body.innerHTML='<tr><td colspan="'+(reportMode?7:11)+'" class="module-empty">'+esc(e.message)+'</td></tr>';}
}
function rowActions(r){const edit=(r.owner===state.user.username&&has('edit-own'))||has('edit-any');return (edit?'<button class="btn soft small" onclick="ModuleUI.edit(\''+esc(r.id)+'\')">ویرایش</button> <button class="btn danger small" onclick="ModuleUI.archive(\''+esc(r.id)+'\')">بایگانی</button>':'—');}
function edit(id){const r=(state.reports||[]).find(x=>String(x.id)===String(id));if(!r)return;go('entry');renderForm(r);}
async function archive(id){if(!confirm('گزارش به بایگانی منتقل شود؟'))return;try{if(online())await call('deleteModuleRecord',token,active,id);else await PWA.localModuleDelete(active,id);await reload();await loadRecords(false);}catch(e){alert(e.message||'بایگانی ناموفق بود.');}}
function stats(rows){const q=rows.reduce((a,r)=>a+(Number(r.quantity)||0),0),w=rows.reduce((a,r)=>a+(Number(r.totalWeight)||0),0);return [['تعداد گزارش',rows.length],['تعداد ضایعات',q],['وزن کل (گرم)',w]].map(x=>'<div class="module-stat"><small>'+x[0]+'</small><strong>'+fa(x[1])+'</strong></div>').join('');}
function renderDashboard(){const r=state.reports||[],s=state.stats||{};$('mw-dashboard').innerHTML=[['تعداد گزارش',s.records??r.length],['تعداد ضایعات',s.quantity??0],['وزن کل (گرم)',s.totalWeight??0]].map(x=>'<div class="module-stat"><small>'+x[0]+'</small><strong>'+fa(x[1])+'</strong></div>').join('');$('mw-latest').innerHTML='<table class="module-table"><thead><tr><th>تاریخ</th><th>اپراتور</th><th>ایستگاه</th><th>محصول</th><th>تعداد</th><th>وزن کل</th></tr></thead><tbody>'+(r.slice(0,8).map(x=>'<tr><td>'+esc(x.date)+'</td><td>'+esc(x.personName)+'</td><td>'+esc(x.station)+'</td><td>'+esc(x.product)+'</td><td>'+fa(x.quantity)+'</td><td>'+fa(x.totalWeight)+'</td></tr>').join('')||'<tr><td colspan="6">گزارشی وجود ندارد.</td></tr>')+'</tbody></table>';}
async function loadBase(){try{const b=online()?await call('getModuleBaseData',token,active):state.base;$('mw-stations').value=(b.stations||[]).join('\n');$('mw-parts').value=(b.parts||[]).join('\n');$('mw-cause-list').value=(b.causes||[]).join('\n');alertBox('mw-base-alert','اطلاعات پایه مشترک دریافت شد.','success');}catch(e){alertBox('mw-base-alert',e.message,'error');}}
async function saveBase(){if(!online()){alertBox('mw-base-alert','ویرایش اطلاعات پایه مشترک در حالت آفلاین مجاز نیست.','error');return;}const split=id=>$(id).value.split(/\r?\n/).map(x=>x.trim()).filter(Boolean);try{await call('saveModuleBaseData',token,active,{stations:split('mw-stations'),parts:split('mw-parts'),causes:split('mw-cause-list')});alertBox('mw-base-alert','فهرست‌های مشترک ذخیره شدند.','success');await reload();}catch(e){alertBox('mw-base-alert',e.message,'error');}}
function renderArchive(){const r=state.archived||[];$('mw-archive').innerHTML=r.map(x=>'<tr><td>'+esc(x.date)+'</td><td>'+esc(x.personName)+'</td><td>'+esc(x.station)+'</td><td>'+esc(x.product)+'</td><td>'+fa(x.quantity)+'</td><td>'+fa(x.totalWeight)+'</td><td>'+esc(x.owner)+'</td><td><button class="btn soft small" onclick="ModuleUI.restore(\''+esc(x.id)+'\')">بازیابی</button></td></tr>').join('')||'<tr><td colspan="8" class="module-empty">بایگانی خالی است یا دسترسی ندارید.</td></tr>';}
async function restore(id){if(!online()){alert('بازیابی بایگانی به اتصال اینترنت نیاز دارد.');return;}try{await call('restoreModuleRecord',token,active,id);await reload();renderArchive();}catch(e){alert(e.message||'بازیابی ناموفق بود.');}}

let permissionUser='',permissionRows=[];
const capabilityLabels={entry:'ثبت گزارش',history:'سوابق شخصی',reports:'مشاهده سوابق مشترک',dashboard:'داشبورد', 'base-data':'اطلاعات پایه',archive:'بایگانی', 'edit-own':'ویرایش گزارش‌های خود', 'edit-any':'ویرایش همه گزارش‌ها'};
function attachUserPermissionButtons(users){
 if(!isAdmin()||!document.getElementById('usersBody'))return;
 const rows=[...document.querySelectorAll('#usersBody tr')];
 rows.forEach((tr,i)=>{
  const u=(users||[])[i];if(!u||u.role==='admin'||tr.querySelector('.module-perm-btn'))return;
  const cell=tr.lastElementChild;if(!cell)return;
  const b=document.createElement('button');b.type='button';b.className='btn soft small module-perm-btn';b.textContent='مجوز ماژول‌ها';b.addEventListener('click',()=>openPermissions(u.username));
  cell.appendChild(b);
 });
}
async function openPermissions(username){
 if(!online()){alert('برای مدیریت مجوزها اتصال اینترنت لازم است.');return;}
 try{
  await refresh();
  const enabled=modules.filter(m=>m.enabled);
  if(!enabled.length){alert('ماژول فعالی برای تنظیم مجوز وجود ندارد.');return;}
  permissionUser=String(username);
  const result=await call('getUserModulePermissions',token,permissionUser);
  permissionRows=result.grants||[];
  let modal=document.getElementById('modulePermissionDialog');
  if(!modal){modal=document.createElement('div');modal.id='modulePermissionDialog';modal.style.cssText='position:fixed;inset:0;z-index:10000;background:rgba(7,20,42,.58);display:flex;align-items:center;justify-content:center;padding:16px;';document.body.appendChild(modal);}
  modal.innerHTML='<div style="background:#fff;border-radius:18px;width:min(560px,100%);max-height:88vh;overflow:auto;padding:20px;box-shadow:0 20px 60px #06152b55" dir="rtl"><div style="display:flex;justify-content:space-between;align-items:center;gap:12px"><h3 style="margin:0">مجوزهای ماژول کاربر</h3><button class="btn soft small" type="button" onclick="ModuleUI.closePermissions()">بستن</button></div><p style="color:#60738b;font-size:13px">کاربر: <b>'+esc(permissionUser)+'</b></p><div class="field"><label>ماژول</label><select id="modulePermSelect">'+enabled.map(m=>'<option value="'+esc(m.id)+'">'+esc(m.title)+'</option>').join('')+'</select></div><div id="modulePermChecks" style="display:grid;grid-template-columns:1fr 1fr;gap:10px;margin:14px 0"></div><div class="module-alert">مجوزهای انتخاب‌شده جایگزین مجوزهای قبلی همین کاربر در ماژول انتخابی می‌شوند. هیچ دسترسی به‌صورت خودکار اعطا نمی‌شود.</div><div class="module-actions"><button class="btn" type="button" onclick="ModuleUI.savePermissions()">ذخیره مجوزها</button><button class="btn soft" type="button" onclick="ModuleUI.closePermissions()">انصراف</button></div></div>';
  const select=document.getElementById('modulePermSelect');select.addEventListener('change',drawPermissionChecks);drawPermissionChecks();modal.style.display='flex';
 }catch(e){alert(e.message||'دریافت مجوزها ناموفق بود.');}
}
function drawPermissionChecks(){
 const moduleId=document.getElementById('modulePermSelect')?.value||'';
 const row=permissionRows.find(x=>x.moduleId===moduleId&&x.active);
 const checks=document.getElementById('modulePermChecks');if(!checks)return;
 checks.innerHTML=Object.keys(capabilityLabels).map(k=>'<label style="display:flex;align-items:center;gap:8px;padding:8px;border:1px solid #e0e8f1;border-radius:10px;font-size:13px"><input type="checkbox" value="'+k+'" '+(row?.capabilities?.includes(k)?'checked':'')+'> '+capabilityLabels[k]+'</label>').join('');
}
async function savePermissions(){
 const moduleId=document.getElementById('modulePermSelect')?.value||'';
 const selected=[...document.querySelectorAll('#modulePermChecks input:checked')].map(x=>x.value);
 try{await call('setUserModulePermissions',token,permissionUser,moduleId,selected);permissionRows=permissionRows.filter(x=>x.moduleId!==moduleId);permissionRows.push({moduleId,capabilities:selected,active:true});alert('مجوزهای انتخاب‌شده ذخیره شدند.');closePermissions();}
 catch(e){alert(e.message||'ذخیره مجوزها ناموفق بود.');}
}
function closePermissions(){const modal=document.getElementById('modulePermissionDialog');if(modal)modal.remove();permissionUser='';permissionRows=[];}

async function afterLogin(){ensure();if(active!=='special-inspector'){document.querySelectorAll('.main > .page').forEach(p=>p.classList.remove('active'));return;}await refresh();}
window.ModuleUI={afterLogin,refresh,switchTo,go,save,clearForm,loadRecords,edit,archive,loadBase,saveBase,restore,attachUserPermissionButtons,openPermissions,savePermissions,closePermissions};
})();