/** سامانه گزارش بازرسان ویژه - نسخه بازطراحی جامع */
const CFG={REPORTS:'مرجع ثبت',USERS:'کاربران',ARCHIVE:'بایگانی',BASE:'اطلاعات پایه',SESSION_SECONDS:21600};
const REPORT_CORE_HEADERS=['شناسه گزارش','کاربر ثبت‌کننده','کد بازرس','نام بازرس','تاریخ شمسی','تاریخ میلادی ISO','شیفت کاری','خط بازرسی','نام مشتری','نام محصول','کلینج اول - کد','کلینج اول - نام','کلینج دوم - کد','کلینج دوم - نام','ناخنی - کد','ناخنی - نام','تست نشتی خشک/اتک - اپراتور ۱ - کد','تست نشتی خشک/اتک - اپراتور ۱ - نام','تست نشتی خشک/اتک - اپراتور ۲ - کد','تست نشتی خشک/اتک - اپراتور ۲ - نام','تست نشتی غوطه‌وری - اپراتور ۱ - کد','تست نشتی غوطه‌وری - اپراتور ۱ - نام','تست نشتی غوطه‌وری - اپراتور ۲ - کد','تست نشتی غوطه‌وری - اپراتور ۲ - نام','تعداد بازرسی‌شده'];
const REPORT_TAIL_HEADERS=['جمع کل عیوب','درصد عیوب','زمان ثبت','آخرین ویرایش','زمان حذف'];
const UH=['نام کاربری','نام نمایشی','نقش','نمک رمز','هش رمز','فعال','کد بازرس'];
function doGet(e){
  if(e && e.parameter && e.parameter.bridge === '1'){
    return HtmlService.createHtmlOutputFromFile('bridge')
      .setTitle('ارتباط امن سامانه گزارش بازرسان ویژه')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('سامانه گزارش بازرسان ویژه')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// API مستقیم JSON؛ هم‌الگوی سامانه ثبت ضایعات (بدون iframe و google.script.run)
function doPost(e){
  let output;
  try{
    const raw=e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const request=JSON.parse(raw);
    const action=String(request.action||'');
    const args=Array.isArray(request.args)?request.args:[];
    const data=bridgeCall(action,args);
    output={ok:true,data:data};
  }catch(error){
    output={ok:false,error:String(error && error.message ? error.message : error)};
  }
  return ContentService
    .createTextOutput(JSON.stringify(output))
    .setMimeType(ContentService.MimeType.JSON);
}

function bridgeCall(action,args){
  const allowed={
    listLoginUsers:listLoginUsers,
    login:login,
    getAppDataV2_20261207:getAppDataV2_20261207,
    saveReport:saveReport,
    deleteReport:deleteReport,
    restoreReport:restoreReport,
    permanentlyDeleteReport:permanentlyDeleteReport,
    addBaseItem:addBaseItem,
    editBaseItem:editBaseItem,
    deleteBaseItem:deleteBaseItem,
    listUsers:listUsers,
    createInspectorUser:createInspectorUser,
    setUserActive:setUserActive,
    resetUserPassword:resetUserPassword,
    editInspectorUser:editInspectorUser,
    deleteInspectorUser:deleteInspectorUser
  };
  action=String(action||'');
  if(!Object.prototype.hasOwnProperty.call(allowed,action)) throw new Error('عملیات درخواستی مجاز نیست.');
  if(!Array.isArray(args)) args=[];
  return allowed[action].apply(null,args);
}
function setupProject_(){
  const ss=SpreadsheetApp.getActive();
  ensureSupport_(ss,CFG.USERS,UH);
  ensureSupport_(ss,CFG.ARCHIVE,REPORT_CORE_HEADERS.concat(REPORT_TAIL_HEADERS));
  if(!ss.getSheetByName(CFG.BASE))throw new Error('برگه اطلاعات پایه پیدا نشد. ابتدا فایل اکسل اصلی را وارد کنید.');
  ensureBaseHeaders_();ensureReportSchemas_();
  [CFG.REPORTS,CFG.USERS,CFG.ARCHIVE].forEach(n=>{
    const sh=ss.getSheetByName(n);sh.setFrozenRows(1);sh.setRightToLeft(true);
    sh.getRange(1,1,1,sh.getLastColumn()).setFontWeight('bold').setWrap(true);
  });
  return 'ساختار تک‌مرجعی آماده است؛ تمام گزارش‌ها فقط در برگه مرجع ثبت ذخیره می‌شوند.';
}

function ensureBaseHeaders_(){const sh=SpreadsheetApp.getActive().getSheetByName(CFG.BASE);if(!sh)throw new Error('برگه اطلاعات پایه پیدا نشد.');const headers=['شیفت کاری','کد بازرس','نام بازرس','کد اپراتور','نام اپراتور','نوع عیب','مشتری','محصول'];const r=sh.getRange(1,1,1,headers.length);r.breakApart();r.setValues([headers]).setFontFamily('Calibri').setFontSize(12).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);sh.setFrozenRows(1);sh.setRightToLeft(true);return true;}
// برگه «ثبت» دیگر در چرخه برنامه استفاده نمی‌شود؛ «مرجع ثبت» تنها منبع گزارش‌هاست.

function isoToJalaliString_(iso,fallback){
  // ISO معتبر، مبنای تبدیل میلادی به شمسی است.
  const s=(iso instanceof Date)?'':String(iso||'').trim();
  const m=s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if(m){
    const d=new Date(Date.UTC(Number(m[1]),Number(m[2])-1,Number(m[3])));
    const f=new Intl.DateTimeFormat('en-US-u-ca-persian-nu-latn',{timeZone:'UTC',year:'numeric',month:'2-digit',day:'2-digit'});
    const p={};f.formatToParts(d).forEach(x=>{if(x.type==='year'||x.type==='month'||x.type==='day')p[x.type]=x.value;});
    return String(p.year)+'/'+String(p.month).padStart(2,'0')+'/'+String(p.day).padStart(2,'0');
  }
  // اگر شیت تاریخ شمسیِ ذخیره‌شده را به Date تبدیل کرده باشد، اجزای همان تاریخ را نگه می‌داریم.
  if(fallback instanceof Date && !isNaN(fallback.getTime()))
    return Utilities.formatDate(fallback,Session.getScriptTimeZone(),'yyyy/MM/dd');
  const f=String(fallback||'').trim();
  const fm=f.match(/^(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})/);
  return fm?fm[1]+'/'+String(fm[2]).padStart(2,'0')+'/'+String(fm[3]).padStart(2,'0'):f;
}
function ensureSupport_(ss,name,headers){let sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name);if(sh.getLastRow()===0){sh.getRange(1,1,1,headers.length).setValues([headers]);return sh;}const old=sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getDisplayValues()[0];if(old[0]!==headers[0]){if(sh.getLastRow()>1)throw new Error('ساختار برگه '+name+' متفاوت است؛ برای جلوگیری از حذف داده، مهاجرت خودکار متوقف شد.');sh.clear();sh.getRange(1,1,1,headers.length).setValues([headers]);}return sh;}
function createOrResetUser_(username,password,displayName,role,inspectorCode){const userRole=normalizeRole_(role||'inspector');if(!username||!password)throw new Error('نام کاربری و رمز عبور الزامی است.');if(userRole==='inspector'&&!/^\d{4}$/.test(String(password)))throw new Error('رمز بازرس باید دقیقاً ۴ رقم عددی باشد.');if(userRole==='admin'&&String(password).length<8)throw new Error('رمز مدیر باید حداقل ۸ نویسه باشد.');const sh=SpreadsheetApp.getActive().getSheetByName(CFG.USERS);if(!sh)throw new Error('ابتدا setupProject را اجرا کنید.');const u=String(username).trim(),v=sh.getDataRange().getValues();let at=0;for(let i=1;i<v.length;i++)if(String(v[i][0])===u){at=i+1;break;}const salt=Utilities.getUuid(),hash=hash_(password,salt),row=[u,displayName||u,userRole,salt,hash,true,String(inspectorCode||'')];if(at)sh.getRange(at,1,1,row.length).setValues([row]);else sh.appendRow(row);return 'کاربر ذخیره شد: '+u;}
function isUserActive_(value){return [true,1].includes(value)||['true','1','بله','فعال','yes'].includes(String(value??'').trim().toLowerCase());}
function listLoginUsers(){const sh=SpreadsheetApp.getActive().getSheetByName(CFG.USERS);if(!sh)return[];return sh.getDataRange().getValues().slice(1).filter(r=>r[0]&&isUserActive_(r[5])).map(r=>({username:String(r[0]),displayName:String(r[1]||r[0])}));}
function normalizeRole_(value){const r=String(value||'').trim().toLowerCase();return ['admin','administrator','ادمین','مدیر','مدیر سامانه','مدیرکل','مدیر کل'].includes(r)?'admin':'inspector';}
function login(username,password){const sh=SpreadsheetApp.getActive().getSheetByName(CFG.USERS);if(!sh)throw new Error('برگه کاربران پیدا نشد.');const v=sh.getDataRange().getValues();let u=null;for(let i=1;i<v.length;i++)if(String(v[i][0]).trim()===String(username).trim()){u=v[i];break;}const active=u&&isUserActive_(u[5]);if(!u||!active)throw new Error('نام کاربری یا رمز عبور صحیح نیست.');const role=normalizeRole_(u[2]);if(role==='inspector'&&!/^\d{4}$/.test(String(password||'')))throw new Error('رمز بازرس باید دقیقاً ۴ رقم عددی باشد.');if(hash_(password,u[3])!==String(u[4]).trim())throw new Error('نام کاربری یا رمز عبور صحیح نیست.');const token=Utilities.getUuid()+Utilities.getUuid(),obj={username:u[0],displayName:u[1],role:role,inspectorCode:String(u[6]||'')};saveSession_(token,obj);return{token,displayName:obj.displayName,role:obj.role};}
// Endpoint اختصاصی نسخه ۲؛ برای جلوگیری از تداخل احتمالی با تابع هم‌نام در فایل‌های قدیمی پروژه
function getAppDataV2_20261207(token){
  const user=session_(token);
  const ss=SpreadsheetApp.getActive();
  if(!ss)throw new Error('به فایل Google Sheets متصل نشد؛ پروژه را از داخل همان فایل شیت باز کنید.');
  ensureReportSchemas_();
  const base=readBase_();
  const reports=readReports_(ss.getSheetByName(CFG.REPORTS),user,false);
  const archived=user.role==='admin'?readReports_(ss.getSheetByName(CFG.ARCHIVE),user,true):[];
  const safeReports=reports.map(clientSafeReport_);
  const safeArchived=archived.map(clientSafeReport_);
  return {
    apiVersion:'2.20261207',
    user:{username:String(user.username),displayName:String(user.displayName||user.username),role:String(user.role||'inspector'),inspectorCode:String(user.inspectorCode||'')},
    base:base||{shifts:[],inspectors:[],operators:[],defects:[],customers:[],products:[]},
    reports:safeReports,
    archived:safeArchived,
    stats:stats_(safeReports)
  };
}
function clientSafeReport_(r){
  const out={};
  Object.keys(r||{}).forEach(k=>{
    const v=r[k];
    if(v instanceof Date) out[k]=Utilities.formatDate(v,Session.getScriptTimeZone(),'yyyy-MM-dd\'T\'HH:mm:ss');
    else if(v===null||['string','number','boolean'].includes(typeof v)) out[k]=v;
    else if(Array.isArray(v)) out[k]=v;
    else if(v&&typeof v==='object'){
      const nested={};
      Object.keys(v).forEach(n=>{
        const x=v[n];
        nested[n]=(x instanceof Date)?Utilities.formatDate(x,Session.getScriptTimeZone(),'yyyy-MM-dd\'T\'HH:mm:ss'):(x===null||['string','number','boolean'].includes(typeof x)?x:String(x));
      });
      out[k]=nested;
    } else out[k]=String(v??'');
  });
  return out;
}
function saveReport(token,d){
  const user=session_(token),ss=SpreadsheetApp.getActive();ensureReportSchemas_();
  const sh=ss.getSheetByName(CFG.REPORTS),schema=reportSchema_(sh),ix=schema.index;
  if(!sh)throw new Error('برگه مرجع ثبت پیدا نشد.');
  if(!d||!/^[0-9]{4}\/[0-9]{2}\/[0-9]{2}$/.test(String(d.date||'')))throw new Error('تاریخ شمسی معتبر را از تقویم انتخاب کنید.');
  const requestedId=String(d.id||'').trim(),v=sh.getDataRange().getValues();let at=0,old=null;
  if(requestedId){for(let i=1;i<v.length;i++)if(String(v[i][ix['شناسه گزارش']])===requestedId){at=i+1;old=v[i];break;}}
  if(requestedId&&!old)throw new Error('گزارشی با این شناسه پیدا نشد؛ برای جلوگیری از ثبت تکراری، ویرایش انجام نشد.');
  if(user.role==='admin'&&!old)throw new Error('مدیر سامانه اجازه ثبت گزارش جدید ندارد؛ فقط می‌تواند سوابق موجود را مشاهده یا ویرایش کند.');
  const oldValue=name=>old?old[ix[name]]:'',id=old?String(oldValue('شناسه گزارش')):String(Utilities.getUuid());
  if(old){if(user.role!=='admin'&&String(oldValue('کاربر ثبت‌کننده'))!==String(user.username))throw new Error('فقط صاحب گزارش یا مدیر سامانه مجاز به ویرایش است.');if(oldValue('زمان حذف'))throw new Error('این گزارش در بایگانی است.');}
  const code=old?String(oldValue('کد بازرس')||''):String(user.inspectorCode||'');
  if(!code)throw new Error('برای این حساب کاربری کد بازرس تعریف نشده است. از بخش مدیریت کاربران، حساب را به یک بازرس در اطلاعات پایه متصل کنید.');
  const base=readBase_(),ins=(base.inspectors||[]).find(x=>String(x.code)===code);
  const inspectorName=old?String(oldValue('نام بازرس')||''):(ins?String(ins.title||''):'');
  if(!inspectorName)throw new Error('کد بازرس متصل به حساب در اطلاعات پایه وجود ندارد؛ اطلاعات پایه یا تنظیم حساب کاربری را بررسی کنید.');
  const oldDefs={};schema.defectNames.forEach(name=>oldDefs[name]=old?Math.max(0,Number(old[ix[name]])||0):0);
  const incomingDefs=normalizeDefects_(d.defects||{}),defs={...oldDefs},activeDefects=(base.defects||[]).map(x=>String(x.title||'').trim()).filter(Boolean);
  activeDefects.forEach(name=>defs[name]=Math.max(0,Number(incomingDefs[name])||0));
  Object.keys(incomingDefs).forEach(name=>{if(!activeDefects.includes(name)&&!Object.prototype.hasOwnProperty.call(oldDefs,name))throw new Error('نوع عیب «'+name+'» در اطلاعات پایه فعال نیست.');defs[name]=Math.max(0,Number(incomingDefs[name])||0);});
  const total=Object.values(defs).reduce((a,b)=>a+(Number(b)||0),0),inspected=Math.max(0,Number(d.inspectedCount)||0),pct=inspected?total/inspected:0,ops=d.operators||{};
  const stages=['کلینج اول','کلینج دوم','ناخنی','تست نشتی خشک/اتک - اپراتور ۱','تست نشتی خشک/اتک - اپراتور ۲','تست نشتی غوطه‌وری در آب - اپراتور ۱','تست نشتی غوطه‌وری در آب - اپراتور ۲'];
  const normalizeCode=value=>String(value||'').trim().replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d)).replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d));
  const operatorByCode={};(base.operators||[]).forEach(x=>{operatorByCode[normalizeCode(x.code)]=String(x.title||'').trim();});
  stages.forEach(stage=>{const c=normalizeCode(ops[stage]);if(c&&!Object.prototype.hasOwnProperty.call(operatorByCode,c))throw new Error('کد اپراتور «'+c+'» برای بخش «'+stage+'» در اطلاعات پایه ثبت نشده است؛ ابتدا آن را ثبت کنید.');});
  const row=new Array(schema.headers.length).fill(''),put=(name,value)=>{if(ix[name]!==undefined)row[ix[name]]=value;};
  put('شناسه گزارش',id);put('کاربر ثبت‌کننده',old?oldValue('کاربر ثبت‌کننده'):user.username);put('کد بازرس',code);put('نام بازرس',inspectorName);
  put('تاریخ شمسی',String(d.date));put('تاریخ میلادی ISO',jalaliToIso_(d.date));put('شیفت کاری',String(d.shift||''));put('خط بازرسی',String(d.line||''));
  put('نام مشتری',String(d.customer||''));put('نام محصول',String(d.product||''));
  const putOperator=(stage,codeHeader,nameHeader)=>{const code=normalizeCode(ops[stage]);put(codeHeader,code);put(nameHeader,code?String(operatorByCode[code]||''):'');};
  putOperator('کلینج اول','کلینج اول - کد','کلینج اول - نام');putOperator('کلینج دوم','کلینج دوم - کد','کلینج دوم - نام');putOperator('ناخنی','ناخنی - کد','ناخنی - نام');
  putOperator('تست نشتی خشک/اتک - اپراتور ۱','تست نشتی خشک/اتک - اپراتور ۱ - کد','تست نشتی خشک/اتک - اپراتور ۱ - نام');
  putOperator('تست نشتی خشک/اتک - اپراتور ۲','تست نشتی خشک/اتک - اپراتور ۲ - کد','تست نشتی خشک/اتک - اپراتور ۲ - نام');
  putOperator('تست نشتی غوطه‌وری در آب - اپراتور ۱','تست نشتی غوطه‌وری - اپراتور ۱ - کد','تست نشتی غوطه‌وری - اپراتور ۱ - نام');
  putOperator('تست نشتی غوطه‌وری در آب - اپراتور ۲','تست نشتی غوطه‌وری - اپراتور ۲ - کد','تست نشتی غوطه‌وری - اپراتور ۲ - نام');
  put('تعداد بازرسی‌شده',inspected);schema.defectNames.forEach(name=>put(name,Math.max(0,Number(defs[name])||0)));
  put('جمع کل عیوب',total);put('درصد عیوب',pct);put('زمان ثبت',old?oldValue('زمان ثبت'):new Date());put('آخرین ویرایش',new Date());put('زمان حذف','');
  if(at)sh.getRange(at,1,1,row.length).setValues([row]);else sh.appendRow(row);
  return{id,total,percentage:pct*100};
}
function deleteReport(token,id){
  const user=session_(token),ss=SpreadsheetApp.getActive();ensureReportSchemas_();
  const sh=ss.getSheetByName(CFG.REPORTS),ar=ss.getSheetByName(CFG.ARCHIVE),ix=reportSchema_(sh).index;
  if(!sh||!ar)throw new Error('برگه مرجع ثبت یا بایگانی پیدا نشد.');
  const lock=LockService.getScriptLock();if(!lock.tryLock(10000))throw new Error('سامانه هم‌زمان در حال پردازش است؛ چند لحظه بعد دوباره تلاش کنید.');
  try{
    const v=sh.getDataRange().getValues(),arch=ar.getDataRange().getValues();let at=-1;
    for(let i=1;i<v.length;i++)if(String(v[i][ix['شناسه گزارش']])===String(id)){at=i;break;}
    if(at<0)throw new Error('گزارش پیدا نشد.');
    const r=v[at];if(user.role!=='admin'&&r[ix['کاربر ثبت‌کننده']]!==user.username)throw new Error('اجازه حذف این گزارش را ندارید.');
    if(!arch.slice(1).some(x=>String(x[ix['شناسه گزارش']])===String(id))){r[ix['زمان حذف']]=new Date();ar.appendRow(r);}
    sh.deleteRow(at+1);return true;
  }finally{lock.releaseLock();}
}
function restoreReport(token,id){
  if(session_(token).role!=='admin')throw new Error('فقط مدیر می‌تواند بازیابی کند.');
  const ss=SpreadsheetApp.getActive();ensureReportSchemas_();
  const ar=ss.getSheetByName(CFG.ARCHIVE),sh=ss.getSheetByName(CFG.REPORTS),ix=reportSchema_(sh).index;
  if(!ar||!sh)throw new Error('برگه مرجع ثبت یا بایگانی پیدا نشد.');
  const lock=LockService.getScriptLock();if(!lock.tryLock(10000))throw new Error('سامانه هم‌زمان در حال پردازش است؛ چند لحظه بعد دوباره تلاش کنید.');
  try{
    const archived=ar.getDataRange().getValues(),live=sh.getDataRange().getValues();let ai=-1;
    for(let i=1;i<archived.length;i++)if(String(archived[i][ix['شناسه گزارش']])===String(id)){ai=i;break;}
    if(ai<0)throw new Error('گزارش بایگانی پیدا نشد.');
    if(!live.some((r,i)=>i>0&&String(r[ix['شناسه گزارش']])===String(id))){const row=archived[ai].slice(0,reportSchema_(ar).headers.length);row[ix['زمان حذف']]='';sh.appendRow(row);}
    ar.deleteRow(ai+1);return true;
  }finally{lock.releaseLock();}
}

function permanentlyDeleteReport(token,id){
  if(session_(token).role!=='admin')throw new Error('فقط مدیر می‌تواند حذف دائمی کند.');
  const sh=SpreadsheetApp.getActive().getSheetByName(CFG.ARCHIVE);if(!sh)throw new Error('برگه بایگانی پیدا نشد.');
  const key=String(id||'').trim();if(!key)throw new Error('شناسه گزارش ارسال نشده است.');
  const lock=LockService.getScriptLock();if(!lock.tryLock(10000))throw new Error('سامانه هم‌زمان در حال پردازش است؛ چند لحظه بعد دوباره تلاش کنید.');
  try{
    const v=sh.getDataRange().getValues();
    for(let i=1;i<v.length;i++)if(String(v[i][0])===key){sh.deleteRow(i+1);return true;}
    throw new Error('رکورد پیدا نشد یا قبلاً حذف دائمی شده است.');
  }finally{lock.releaseLock();}
}
function addBaseItem(token,group,code,title){
  if(session_(token).role!=='admin')throw new Error('فقط مدیر مجاز است.');
  ensureBaseHeaders_();
  title=String(title||'').trim();
  code=String(code||'').trim();
  if(!title)throw new Error('عنوان را وارد کنید.');
  const sh=SpreadsheetApp.getActive().getSheetByName(CFG.BASE);
  const map={شیفت:[1],بازرس:[2,3],اپراتور:[4,5],عیب:[6],مشتری:[7],محصول:[8]};
  const cols=map[group];
  if(!cols)throw new Error('گروه اطلاعات پایه نامعتبر است.');
  if((group==='بازرس'||group==='اپراتور')&&!code)throw new Error('کد الزامی است.');
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(10000))throw new Error('سامانه هم‌زمان در حال ثبت اطلاعات است؛ دوباره تلاش کنید.');
  try{
    const last=sh.getLastRow();
    if(last>=2){
      const values=sh.getRange(2,cols[0],last-1,cols.length).getDisplayValues();
      const norm=v=>String(v||'').trim().replace(/\s+/g,' ').toLocaleLowerCase();
      for(let i=0;i<values.length;i++){
        const existingCode=norm(values[i][0]);
        const existingTitle=norm(values[i][cols.length===2?1:0]);
        if(group==='بازرس'||group==='اپراتور'){
          if(existingCode&&existingCode===norm(code))throw new Error('این کد قبلاً به شخص دیگری اختصاص داده شده است.');
        }else if(existingTitle&&existingTitle===norm(title)){
          throw new Error('این مورد قبلاً در اطلاعات پایه ثبت شده است.');
        }
      }
    }
    const end=Math.max(sh.getLastRow(),2);
    let row=2;
    for(;row<=end;row++){
      const empty=cols.every(c=>sh.getRange(row,c).getValue()===''||sh.getRange(row,c).getValue()===null);
      if(empty)break;
    }
    if(cols.length===2)sh.getRange(row,cols[0],1,2).setValues([[code,title]]);
    else sh.getRange(row,cols[0]).setValue(title);
    return true;
  }finally{lock.releaseLock();}
}

function editBaseItem(token,group,rowNumber,code,title){
  if(session_(token).role!=='admin')throw new Error('فقط مدیر مجاز است.');
  const sh=SpreadsheetApp.getActive().getSheetByName(CFG.BASE),row=Number(rowNumber),map={شیفت:{cols:[1]},بازرس:{cols:[2,3]},اپراتور:{cols:[4,5]},عیب:{cols:[6]},مشتری:{cols:[7]},محصول:{cols:[8]}},cfg=map[group];
  if(!cfg||!Number.isInteger(row)||row<2||row>sh.getLastRow())throw new Error('ردیف اطلاعات پایه معتبر نیست.');
  title=String(title||'').trim();if(!title)throw new Error('عنوان نمی‌تواند خالی باشد.');
  if(cfg.cols.length===2){
    code=String(code||'').trim();if(!code)throw new Error('کد الزامی است.');
    const lock=LockService.getScriptLock();if(!lock.tryLock(10000))throw new Error('سامانه هم‌زمان در حال پردازش است؛ دوباره تلاش کنید.');
    try{
      const norm=v=>String(v||'').trim().replace(/\s+/g,' ').toLocaleLowerCase();
      for(let r=2;r<=sh.getLastRow();r++){
        if(r===row)continue;
        const existing=String(sh.getRange(r,cfg.cols[0]).getDisplayValue());
        if(norm(existing)&&norm(existing)===norm(code))throw new Error('این کد قبلاً به شخص دیگری اختصاص داده شده است.');
      }
      sh.getRange(row,cfg.cols[0],1,2).setValues([[code,title]]);
    }finally{lock.releaseLock();}
  }else sh.getRange(row,cfg.cols[0]).setValue(title);
  return true;
}
function deleteBaseItem(token,group,rowNumber){if(session_(token).role!=='admin')throw new Error('فقط مدیر مجاز است.');const sh=SpreadsheetApp.getActive().getSheetByName(CFG.BASE),row=Number(rowNumber),map={شیفت:[1],بازرس:[2,3],اپراتور:[4,5],عیب:[6],مشتری:[7],محصول:[8]},cols=map[group];if(!cols||!Number.isInteger(row)||row<2||row>sh.getLastRow())throw new Error('رکورد اطلاعات پایه معتبر نیست.');const current=sh.getRange(row,cols[0],1,cols.length).getDisplayValues()[0];if(!current.some(v=>String(v).trim()))throw new Error('این رکورد قبلاً حذف شده است.');sh.getRange(row,cols[0],1,cols.length).clearContent();return true;}
function setBaseItemActive(token,group,codeOrTitle,active){if(session_(token).role!=='admin')throw new Error('فقط مدیر مجاز است.');const sh=SpreadsheetApp.getActive().getSheetByName(CFG.BASE),cfg={شیفت:{col:1},بازرس:{col:2,name:3},اپراتور:{col:4,name:5},عیب:{col:6},مشتری:{col:7},محصول:{col:8}}[group];if(!cfg)throw new Error('گروه نامعتبر است.');for(let r=2;r<=sh.getLastRow();r++){const key=String(sh.getRange(r,cfg.col).getDisplayValue()),name=String(sh.getRange(r,cfg.name||cfg.col).getDisplayValue());if(key===String(codeOrTitle)||name===String(codeOrTitle)){if(active===false)sh.getRange(r,cfg.col,1,cfg.name?2:1).clearContent();return true;}}throw new Error('مورد پیدا نشد.');}
function initializeFirstAdmin_(){
  const ss=SpreadsheetApp.getActive(),sh=ss.getSheetByName(CFG.USERS);
  if(!sh)throw new Error('ابتدا تابع setupProject_ را روی کپی آزمایشی اجرا کنید.');
  const ui=SpreadsheetApp.getUi(),lock=LockService.getScriptLock();
  if(!lock.tryLock(10000))throw new Error('سامانه هم‌زمان در حال پردازش است؛ دوباره تلاش کنید.');
  try{
    let rows=sh.getDataRange().getValues();
    if(rows.slice(1).some(r=>String(r[2]).trim().toLowerCase()==='admin'&&isUserActive_(r[5])))throw new Error('حساب مدیر فعال از قبل وجود دارد؛ ساخت مدیر اولیه مجاز نیست.');
    const u=ui.prompt('ساخت مدیر اولیه','نام کاربری مدیر را وارد کنید:',ui.ButtonSet.OK_CANCEL);
    if(u.getSelectedButton()!==ui.Button.OK)return 'عملیات لغو شد.';
    const username=String(u.getResponseText()||'').trim();
    if(!username)throw new Error('نام کاربری نمی‌تواند خالی باشد.');
    rows=sh.getDataRange().getValues();
    if(rows.slice(1).some(r=>String(r[0]).trim()===username))throw new Error('این نام کاربری قبلاً وجود دارد؛ برای جلوگیری از تغییر حساب موجود، نام دیگری انتخاب کنید.');
    const p=ui.prompt('رمز مدیر اولیه','رمز عبور حداقل ۸ نویسه‌ای را وارد کنید:',ui.ButtonSet.OK_CANCEL);
    if(p.getSelectedButton()!==ui.Button.OK)return 'عملیات لغو شد.';
    const password=String(p.getResponseText()||'');
    if(password.length<8)throw new Error('رمز باید حداقل ۸ نویسه باشد.');
    const n=ui.prompt('نام نمایشی مدیر','نام نمایشی را وارد کنید:',ui.ButtonSet.OK_CANCEL);
    if(n.getSelectedButton()!==ui.Button.OK)return 'عملیات لغو شد.';
    const displayName=String(n.getResponseText()||username).trim()||username;
    const salt=Utilities.getUuid(),hash=hash_(password,salt);
    sh.appendRow([username,displayName,'admin',salt,hash,true,'']);
    return 'حساب مدیر اولیه با موفقیت ایجاد شد. رمز خام در شیت ذخیره نشده است.';
  }finally{lock.releaseLock();}
}
function createInspectorUser(token,username,password,name,code){if(session_(token).role!=='admin')throw new Error('فقط مدیر مجاز است.');username=String(username||'').trim();if(!username)throw new Error('نام کاربری الزامی است.');if(!/^\d{4}$/.test(String(password||'')))throw new Error('رمز بازرس باید دقیقاً ۴ رقم عددی باشد.');const users=SpreadsheetApp.getActive().getSheetByName(CFG.USERS);if(!users)throw new Error('برگه کاربران پیدا نشد.');const existing=users.getDataRange().getDisplayValues().slice(1).some(r=>String(r[0]).trim()===username);if(existing)throw new Error('این نام کاربری قبلاً ثبت شده است.');const b=readBase_();if(!(b.inspectors||[]).some(x=>String(x.code)===String(code)))throw new Error('کد بازرس در اطلاعات پایه موجود نیست.');return createOrResetUser_(username,password,name,'inspector',code);}
function listUsers(token){if(session_(token).role!=='admin')throw new Error('دسترسی مدیر لازم است.');const sh=SpreadsheetApp.getActive().getSheetByName(CFG.USERS);return sh.getDataRange().getDisplayValues().slice(1).filter(r=>r[0]).map(r=>({username:r[0],displayName:r[1],role:r[2],active:isUserActive_(r[5]),inspectorCode:r[6]}));}
function setUserActive(token,username,active){if(session_(token).role!=='admin')throw new Error('دسترسی مدیر لازم است.');const sh=SpreadsheetApp.getActive().getSheetByName(CFG.USERS),v=sh.getDataRange().getValues();for(let i=1;i<v.length;i++)if(String(v[i][0])===String(username)){sh.getRange(i+1,6).setValue(active===true||active===1||['true','1','بله','فعال','yes'].includes(String(active??'').trim().toLowerCase()));return true;}throw new Error('کاربر پیدا نشد.');}
function resetUserPassword(token,username,password){if(session_(token).role!=='admin')throw new Error('دسترسی مدیر لازم است.');if(!/^\d{4}$/.test(String(password||'')))throw new Error('رمز بازرس باید دقیقاً ۴ رقم عددی باشد.');const sh=SpreadsheetApp.getActive().getSheetByName(CFG.USERS),v=sh.getDataRange().getValues();for(let i=1;i<v.length;i++)if(String(v[i][0])===String(username)){if(normalizeRole_(v[i][2])==='admin')throw new Error('رمز حساب مدیر از این بخش قابل تغییر نیست.');const salt=Utilities.getUuid();sh.getRange(i+1,4,1,2).setValues([[salt,hash_(password,salt)]]);return true;}throw new Error('کاربر پیدا نشد.');}
function editInspectorUser(token,oldUsername,newUsername,displayName,inspectorCode){
  if(session_(token).role!=='admin')throw new Error('دسترسی مدیر لازم است.');
  oldUsername=String(oldUsername||'').trim();
  newUsername=String(newUsername||'').trim();
  displayName=String(displayName||'').trim();
  inspectorCode=String(inspectorCode||'').trim();
  if(!newUsername)throw new Error('نام کاربری جدید الزامی است.');
  if(newUsername.toLowerCase()==='admin')throw new Error('نام کاربری admin رزرو شده است.');
  if(!displayName)throw new Error('نام نمایشی الزامی است.');
  if(!inspectorCode)throw new Error('کد بازرس الزامی است.');
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(10000))throw new Error('سامانه هم‌زمان در حال پردازش است؛ چند لحظه بعد دوباره تلاش کنید.');
  try{
    const ss=SpreadsheetApp.getActive(),users=ss.getSheetByName(CFG.USERS);
    if(!users)throw new Error('برگه کاربران پیدا نشد.');
    const rows=users.getDataRange().getValues();
    let userRow=0;
    for(let i=1;i<rows.length;i++){
      const current=String(rows[i][0]||'').trim();
      if(current===oldUsername)userRow=i+1;
      if(current.toLowerCase()===newUsername.toLowerCase()&&current!==oldUsername)throw new Error('این نام کاربری قبلاً ثبت شده است.');
    }
    if(!userRow)throw new Error('کاربر پیدا نشد.');
    if(normalizeRole_(rows[userRow-1][2])==='admin')throw new Error('حساب مدیر قابل ویرایش از این بخش نیست.');
    const base=readBase_();
    if(!(base.inspectors||[]).some(x=>String(x.code).trim()===inspectorCode))throw new Error('کد بازرس در اطلاعات پایه موجود نیست.');
    // شناسه مالک در سوابق جاری و بایگانی نیز به‌روزرسانی می‌شود تا سوابق قبلی باقی بمانند.
    [CFG.REPORTS,CFG.ARCHIVE].forEach(function(sheetName){
      const reportSheet=ss.getSheetByName(sheetName);
      if(!reportSheet||reportSheet.getLastRow()<2)return;
      const ownerRange=reportSheet.getRange(2,2,reportSheet.getLastRow()-1,1);
      const owners=ownerRange.getValues();
      owners.forEach(function(row,index){
        if(String(row[0]||'').trim()===oldUsername)reportSheet.getRange(index+2,2).setValue(newUsername);
      });
    });
    users.getRange(userRow,1,1,2).setValues([[newUsername,displayName]]);
    users.getRange(userRow,7).setValue(inspectorCode);
    return {success:true,username:newUsername};
  }finally{lock.releaseLock();}
}
function deleteInspectorUser(token,username){if(session_(token).role!=='admin')throw new Error('دسترسی مدیر لازم است.');const sh=SpreadsheetApp.getActive().getSheetByName(CFG.USERS),v=sh.getDataRange().getValues();for(let i=1;i<v.length;i++)if(String(v[i][0])===String(username)){if(normalizeRole_(v[i][2])==='admin')throw new Error('حساب مدیر قابل حذف نیست.');sh.deleteRow(i+1);return true;}throw new Error('کاربر پیدا نشد.');}
function readBase_(){const sh=SpreadsheetApp.getActive().getSheetByName(CFG.BASE);if(!sh)throw new Error('برگه اطلاعات پایه وجود ندارد.');const v=sh.getDataRange().getDisplayValues(),out={shifts:[],inspectors:[],operators:[],defects:[],customers:[],products:[]};for(let r=1;r<v.length;r++){const x=v[r],row=r+1;if(x[0])out.shifts.push({title:x[0],row});if(x[1]&&x[2])out.inspectors.push({code:x[1],title:x[2],row});if(x[3]&&x[4])out.operators.push({code:x[3],title:x[4],row});if(x[5])out.defects.push({title:String(x[5]).trim()==='دفرگی'?'دفرمگی':String(x[5]).trim(),row});if(x[6])out.customers.push({title:x[6],row});if(x[7])out.products.push({title:x[7],row});}return out;}
function normalizeDefects_(input){
  const defects=(input&&typeof input==='object'&&!Array.isArray(input))?{...input}:{},legacy=Math.max(0,Number(input&&input['دفرگی'])||0);
  if(Object.prototype.hasOwnProperty.call(defects,'دفرگی')||Object.prototype.hasOwnProperty.call(defects,'دفرمگی'))defects['دفرمگی']=Math.max(0,Number(defects['دفرمگی'])||0)+legacy;
  delete defects['دفرگی'];
  Object.keys(defects).forEach(k=>{const n=Number(defects[k]);defects[k]=Number.isFinite(n)?Math.max(0,n):0;});return defects;
}
function ensureReportSchemas_(){
  const ss=SpreadsheetApp.getActive(),base=readBase_();let reports=ss.getSheetByName(CFG.REPORTS),archive=ss.getSheetByName(CFG.ARCHIVE);
  if(!reports)reports=ss.insertSheet(CFG.REPORTS);if(!archive)archive=ss.insertSheet(CFG.ARCHIVE);
  const names=(base.defects||[]).map(x=>String(x.title||'').trim()).filter(Boolean).map(x=>x==='دفرگی'?'دفرمگی':x);
  ensureOneReportSchema_(reports,names);ensureOneReportSchema_(archive,names);
  formatAndRepairReportSheet_(reports);formatAndRepairReportSheet_(archive);
}
function formatAndRepairReportSheet_(sh){
  if(!sh||sh.getLastColumn()<1)return;
  const schema=reportSchema_(sh),ix=schema.index,last=sh.getLastRow(),width=schema.headers.length;
  const numberHeaders=['تعداد بازرسی‌شده','جمع کل عیوب'].concat(schema.defectNames);
  numberHeaders.forEach(name=>{if(ix[name]!==undefined&&last>=2)sh.getRange(2,ix[name]+1,last-1,1).setNumberFormat('0');});
  if(ix['درصد عیوب']!==undefined&&last>=2)sh.getRange(2,ix['درصد عیوب']+1,last-1,1).setNumberFormat('0.00%');
  if(last<2)return;
  const rows=sh.getRange(2,1,last-1,width).getValues();
  const base=readBase_(),normalizeCode=value=>String(value||'').trim().replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d)).replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d)),operatorByCode={};
  (base.operators||[]).forEach(x=>{operatorByCode[normalizeCode(x.code)]=String(x.title||'').trim();});
  const operatorPairs=[['کلینج اول - کد','کلینج اول - نام'],['کلینج دوم - کد','کلینج دوم - نام'],['ناخنی - کد','ناخنی - نام'],['تست نشتی خشک/اتک - اپراتور ۱ - کد','تست نشتی خشک/اتک - اپراتور ۱ - نام'],['تست نشتی خشک/اتک - اپراتور ۲ - کد','تست نشتی خشک/اتک - اپراتور ۲ - نام'],['تست نشتی غوطه‌وری - اپراتور ۱ - کد','تست نشتی غوطه‌وری - اپراتور ۱ - نام'],['تست نشتی غوطه‌وری - اپراتور ۲ - کد','تست نشتی غوطه‌وری - اپراتور ۲ - نام']];
  rows.forEach(row=>operatorPairs.forEach(([codeName,nameName])=>{if(ix[codeName]!==undefined&&ix[nameName]!==undefined){const code=normalizeCode(row[ix[codeName]]);if(code&&operatorByCode[code])row[ix[nameName]]=operatorByCode[code];}}));
  sh.getRange(2,1,rows.length,width).setValues(rows);
  const totalCol=ix['جمع کل عیوب'],pctCol=ix['درصد عیوب'],countCol=ix['تعداد بازرسی‌شده'];
  const updates=rows.map(row=>{
    const total=schema.defectNames.reduce((sum,name)=>sum+(Number(row[ix[name]])||0),0);
    const count=Math.max(0,Number(row[countCol])||0);
    row[totalCol]=total;row[pctCol]=count?total/count:0;
    return [total,row[pctCol]];
  });
  sh.getRange(2,totalCol+1,updates.length,1).setValues(updates.map(x=>[x[0]]));
  sh.getRange(2,pctCol+1,updates.length,1).setValues(updates.map(x=>[x[1]]));
}
function ensureOneReportSchema_(sh,baseNames){
  const width=Math.max(1,sh.getLastColumn()),oldH=sh.getRange(1,1,1,width).getDisplayValues()[0].map(x=>String(x||'').trim());
  const fixed=new Set(REPORT_CORE_HEADERS.concat(REPORT_TAIL_HEADERS,['عیوب (JSON)','شناسه کاربر ثبت‌کننده'])),names=[];
  oldH.forEach(n=>{if(n&&!fixed.has(n)&&!names.includes(n))names.push(n==='دفرگی'?'دفرمگی':n);});
  baseNames.forEach(n=>{if(n&&!names.includes(n))names.push(n);});
  const headers=REPORT_CORE_HEADERS.concat(names,REPORT_TAIL_HEADERS);
  if(oldH.length===headers.length&&headers.every((h,i)=>oldH[i]===h))return;
  const oldRows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,width).getValues():[],oi={};
  oldH.forEach((h,i)=>{if(h)oi[h]=i;});
  const migrated=[];
  oldRows.forEach(old=>{
    if(oi['شناسه گزارش']===undefined||!old[oi['شناسه گزارش']])return;
    const row=new Array(headers.length).fill('');
    REPORT_CORE_HEADERS.forEach(n=>{if(oi[n]!==undefined)row[headers.indexOf(n)]=old[oi[n]];});
    let json={};if(oi['عیوب (JSON)']!==undefined&&old[oi['عیوب (JSON)']]){try{json=normalizeDefects_(JSON.parse(old[oi['عیوب (JSON)']]));}catch(e){throw new Error('اطلاعات عیوب در شیت «'+sh.getName()+'» قابل خواندن نیست؛ ساختار بدون تغییر باقی ماند.');}}
    names.forEach(n=>{const direct=oi[n]!==undefined?old[oi[n]]:undefined;row[headers.indexOf(n)]=Math.max(0,Number(direct!==undefined&&direct!==''?direct:json[n])||0);});
    const total=names.reduce((sum,n)=>sum+(Number(row[headers.indexOf(n)])||0),0),count=Math.max(0,Number(row[headers.indexOf('تعداد بازرسی‌شده')])||0);
    REPORT_TAIL_HEADERS.forEach(n=>{if(oi[n]!==undefined)row[headers.indexOf(n)]=old[oi[n]];});
    row[headers.indexOf('جمع کل عیوب')]=total;row[headers.indexOf('درصد عیوب')]=count?total/count*100:0;migrated.push(row);
  });
  sh.clearContents();sh.getRange(1,1,1,headers.length).setValues([headers]);if(migrated.length)sh.getRange(2,1,migrated.length,headers.length).setValues(migrated);
  sh.setFrozenRows(1);sh.setRightToLeft(true);sh.getRange(1,1,1,headers.length).setFontWeight('bold').setWrap(true).setHorizontalAlignment('center');
}
function reportSchema_(sh){
  const headers=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(x=>String(x||'').trim()),index={};
  headers.forEach((n,i)=>{if(n)index[n]=i;});
  const defectNames=headers.filter(n=>n&&!REPORT_CORE_HEADERS.includes(n)&&!REPORT_TAIL_HEADERS.includes(n)&&n!=='عیوب (JSON)');
  return{headers,index,defectNames};
}
function readReports_(sh,user,archived){
  if(!sh||sh.getLastRow()<2)return[];
  const schema=reportSchema_(sh),ix=schema.index,values=sh.getDataRange().getValues(),out=[];
  for(let i=1;i<values.length;i++){
    const r=values[i];
    if(!r[ix['شناسه گزارش']])continue;
    if(!archived&&r[ix['زمان حذف']])continue;
    const defects={};
    schema.defectNames.forEach(name=>{defects[name]=Math.max(0,Number(r[ix[name]])||0);});
    const inspectedCount=Number(r[ix['تعداد بازرسی‌شده']])||0;
    const total=Object.values(defects).reduce((sum,value)=>sum+(Number(value)||0),0);
    const percentage=inspectedCount?total/inspectedCount*100:0;
    const operators={
      'کلینج اول':r[ix['کلینج اول - کد']],
      'کلینج دوم':r[ix['کلینج دوم - کد']],
      'ناخنی':r[ix['ناخنی - کد']],
      'تست نشتی خشک/اتک - اپراتور ۱':r[ix['تست نشتی خشک/اتک - اپراتور ۱ - کد']],
      'تست نشتی خشک/اتک - اپراتور ۲':r[ix['تست نشتی خشک/اتک - اپراتور ۲ - کد']],
      'تست نشتی غوطه‌وری در آب - اپراتور ۱':r[ix['تست نشتی غوطه‌وری - اپراتور ۱ - کد']],
      'تست نشتی غوطه‌وری در آب - اپراتور ۲':r[ix['تست نشتی غوطه‌وری - اپراتور ۲ - کد']]
    };
    out.push({
      id:r[ix['شناسه گزارش']],owner:r[ix['کاربر ثبت‌کننده']],
      inspectorCode:r[ix['کد بازرس']],inspectorName:r[ix['نام بازرس']],
      date:r[ix['تاریخ شمسی']],dateISO:r[ix['تاریخ میلادی ISO']],
      shift:r[ix['شیفت کاری']],line:r[ix['خط بازرسی']],
      customer:r[ix['نام مشتری']],product:r[ix['نام محصول']],
      operators,inspectedCount,defects,total,percentage,
      createdAt:r[ix['زمان ثبت']],deletedAt:r[ix['زمان حذف']]
    });
  }
  return out;
}
function stats_(rows){return{count:rows.length,inspected:rows.reduce((a,r)=>a+(Number(r.inspectedCount)||0),0),defects:rows.reduce((a,r)=>a+(Number(r.total)||0),0)};}
function saveSession_(token,user){const props=PropertiesService.getScriptProperties(),now=Date.now(),all=props.getProperties();Object.keys(all).forEach(function(k){if(k.indexOf('sess_')===0){try{const x=JSON.parse(all[k]);if(!x.expiresAt||x.expiresAt<=now)props.deleteProperty(k);}catch(e){props.deleteProperty(k);}}});props.setProperty('sess_'+token,JSON.stringify({user:user,expiresAt:now+CFG.SESSION_SECONDS*1000}));}
function session_(token){if(!token||typeof token!=='string')throw new Error('نشست ورود ارسال نشده است؛ لطفاً دوباره وارد شوید.');const props=PropertiesService.getScriptProperties(),key='sess_'+token;let raw=props.getProperty(key),record=null;if(raw){try{record=JSON.parse(raw);}catch(e){props.deleteProperty(key);throw new Error('اطلاعات نشست خراب است؛ لطفاً دوباره وارد شوید.');}}else{const legacy=CacheService.getScriptCache().get(key);if(legacy){try{record={user:JSON.parse(legacy),expiresAt:Date.now()+CFG.SESSION_SECONDS*1000};}catch(e){throw new Error('اطلاعات نشست خراب است؛ لطفاً دوباره وارد شوید.');}}}if(!record||!record.user||!record.user.username||Number(record.expiresAt)<=Date.now()){props.deleteProperty(key);CacheService.getScriptCache().remove(key);throw new Error('نشست منقضی شده است؛ دوباره وارد شوید.');}let user=record.user;const users=SpreadsheetApp.getActive().getSheetByName(CFG.USERS);if(!users)throw new Error('برگه کاربران پیدا نشد.');const rows=users.getDataRange().getValues();let current=null;for(let i=1;i<rows.length;i++){if(String(rows[i][0]).trim()===String(user.username).trim()){current=rows[i];break;}}if(!current||!isUserActive_(current[5])){props.deleteProperty(key);CacheService.getScriptCache().remove(key);throw new Error('دسترسی این حساب غیرفعال شده است؛ دوباره با مدیر سامانه تماس بگیرید.');}user.role=normalizeRole_(current[2]);user.displayName=String(current[1]||user.username);user.inspectorCode=String(current[6]||'');props.setProperty(key,JSON.stringify({user:user,expiresAt:Date.now()+CFG.SESSION_SECONDS*1000}));return user;}
function hash_(p,s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s)+'|'+String(p),Utilities.Charset.UTF_8).map(b=>(b+256).toString(16).slice(-2)).join('');}
function jalaliToIso_(s){const v=String(s||'').replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d)).replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d)).trim();const m=v.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);if(!m)throw new Error('تاریخ شمسی را از تقویم انتخاب کنید.');const jy=Number(m[1]),jm=Number(m[2]),jd=Number(m[3]);if(jy<1200||jy>1600||jm<1||jm>12||jd<1||jd>31)throw new Error('تاریخ شمسی نامعتبر است.');const g=jalaliToGregorian_(jy,jm,jd);return Utilities.formatDate(new Date(Date.UTC(g.gy,g.gm-1,g.gd)),'GMT','yyyy-MM-dd');}
function jalaliToGregorian_(jy,jm,jd){const fmt=new Intl.DateTimeFormat('en-US-u-ca-persian-nu-latn',{timeZone:'UTC',year:'numeric',month:'numeric',day:'numeric'});const start=Date.UTC(jy+621,2,19),end=Date.UTC(jy+622,3,2);for(let t=start;t<=end;t+=86400000){const d=new Date(t),parts={};fmt.formatToParts(d).forEach(p=>{if(p.type==='year'||p.type==='month'||p.type==='day')parts[p.type]=Number(p.value);});if(parts.year===jy&&parts.month===jm&&parts.day===jd)return{gy:d.getUTCFullYear(),gm:d.getUTCMonth()+1,gd:d.getUTCDate()};}throw new Error('این روز در تقویم شمسی وجود ندارد.');}

function runSetupProject(){return setupProject_();}
