/** سامانه گزارش بازرسان ویژه - نسخه بازطراحی جامع */
const CFG={REPORTS:'مرجع ثبت',USERS:'کاربران',ARCHIVE:'بایگانی',BASE:'اطلاعات پایه',SESSION_SECONDS:21600};
const REPORT_CORE_HEADERS=['شناسه گزارش','کاربر ثبت‌کننده','کد بازرس','نام بازرس','تاریخ شمسی','تاریخ میلادی ISO','شیفت کاری','خط بازرسی','نام مشتری','نام محصول','کلینج اول - کد','کلینج اول - نام','کلینج دوم - کد','کلینج دوم - نام','ناخنی - کد','ناخنی - نام','تست نشتی خشک/اتک - اپراتور ۱ - کد','تست نشتی خشک/اتک - اپراتور ۱ - نام','تست نشتی خشک/اتک - اپراتور ۲ - کد','تست نشتی خشک/اتک - اپراتور ۲ - نام','تست نشتی غوطه‌وری - اپراتور ۱ - کد','تست نشتی غوطه‌وری - اپراتور ۱ - نام','تست نشتی غوطه‌وری - اپراتور ۲ - کد','تست نشتی غوطه‌وری - اپراتور ۲ - نام','تعداد بازرسی‌شده'];
const REPORT_TAIL_HEADERS=['جمع کل عیوب','درصد عیوب','زمان ثبت','آخرین ویرایش','زمان حذف'];
const REPORT_OPERATOR_PAIRS=[['کلینج اول','کلینج اول - کد','کلینج اول - نام'],['کلینج دوم','کلینج دوم - کد','کلینج دوم - نام'],['ناخنی','ناخنی - کد','ناخنی - نام'],['تست نشتی خشک/اتک','تست نشتی خشک/اتک - اپراتور ۱ - کد','تست نشتی خشک/اتک - اپراتور ۱ - نام'],['تست نشتی خشک/اتک','تست نشتی خشک/اتک - اپراتور ۲ - کد','تست نشتی خشک/اتک - اپراتور ۲ - نام'],['تست نشتی غوطه‌وری در آب','تست نشتی غوطه‌وری - اپراتور ۱ - کد','تست نشتی غوطه‌وری - اپراتور ۱ - نام'],['تست نشتی غوطه‌وری در آب','تست نشتی غوطه‌وری - اپراتور ۲ - کد','تست نشتی غوطه‌وری - اپراتور ۲ - نام']];
const REPORT_MAIN_HEADERS=['ردیف','تاریخ شمسی','کد بازرس','نام بازرس','شیفت کاری','خط بازرسی','نام مشتری','نام محصول','تعداد بازرسی‌شده'];
const REPORT_SYSTEM_HEADERS=['شناسه گزارش','کاربر ثبت‌کننده','تاریخ میلادی ISO','زمان ثبت','آخرین ویرایش','زمان حذف','اپراتورها (JSON)'];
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
    const sh=ss.getSheetByName(n);sh.setFrozenRows((n===CFG.REPORTS||n===CFG.ARCHIVE)?3:1);sh.setRightToLeft(true);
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
function ensureSupport_(ss,name,headers){let sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name);if(sh.getLastRow()===0){sh.getRange(1,1,1,headers.length).setValues([headers]);return sh;}const old=sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getDisplayValues()[0];if(name===CFG.ARCHIVE&&old[0]==='ردیف')return sh;if(old[0]!==headers[0]){if(sh.getLastRow()>1)throw new Error('ساختار برگه '+name+' متفاوت است؛ برای جلوگیری از حذف داده، مهاجرت خودکار متوقف شد.');sh.clear();sh.getRange(1,1,1,headers.length).setValues([headers]);}return sh;}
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
  if(requestedId){for(let i=3;i<v.length;i++)if(String(v[i][ix['شناسه گزارش']])===requestedId){at=i+1;old=v[i];break;}}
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
  const total=Object.values(defs).reduce((a,b)=>a+(Number(b)||0),0),inspected=Math.max(0,Number(d.inspectedCount)||0),pct=inspected?total/inspected:0,rawOps=d.operators||{};
  const stages=['کلینج اول','کلینج دوم','ناخنی','تست نشتی خشک/اتک','تست نشتی غوطه‌وری در آب'];
  const legacyKeys={'کلینج اول':['کلینج اول'],'کلینج دوم':['کلینج دوم'],'ناخنی':['ناخنی'],'تست نشتی خشک/اتک':['تست نشتی خشک/اتک - اپراتور ۱','تست نشتی خشک/اتک - اپراتور ۲'],'تست نشتی غوطه‌وری در آب':['تست نشتی غوطه‌وری در آب - اپراتور ۱','تست نشتی غوطه‌وری در آب - اپراتور ۲']};
  const normalizeCode=value=>String(value||'').trim().replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d)).replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d));
  const operatorByCode={};(base.operators||[]).forEach(x=>{operatorByCode[normalizeCode(x.code)]=String(x.title||'').trim();});
  const ops={};stages.forEach(stage=>{let list=Array.isArray(rawOps[stage])?rawOps[stage]:(rawOps[stage]?[rawOps[stage]]:[]);if(!list.length)list=(legacyKeys[stage]||[]).map(k=>rawOps[k]).filter(Boolean);ops[stage]=list.map(normalizeCode).filter(Boolean);ops[stage].forEach(c=>{if(!Object.prototype.hasOwnProperty.call(operatorByCode,c))throw new Error('کد اپراتور «'+c+'» برای بخش «'+stage+'» در اطلاعات پایه ثبت نشده است؛ ابتدا آن را ثبت کنید.');});});
  const row=new Array(schema.headers.length).fill(''),put=(name,value)=>{if(ix[name]!==undefined)row[ix[name]]=value;};
  put('شناسه گزارش',id);put('کاربر ثبت‌کننده',old?oldValue('کاربر ثبت‌کننده'):user.username);put('کد بازرس',code);put('نام بازرس',inspectorName);
  put('تاریخ شمسی',String(d.date));put('تاریخ میلادی ISO',jalaliToIso_(d.date));put('شیفت کاری',String(d.shift||''));put('خط بازرسی',String(d.line||''));
  put('نام مشتری',String(d.customer||''));put('نام محصول',String(d.product||''));
  const putLegacy=(stage,codeHeader,nameHeader,pos)=>{const c=ops[stage][pos]||'';put(codeHeader,c);put(nameHeader,c?String(operatorByCode[c]||''):'');};
  putLegacy('کلینج اول','کلینج اول - کد','کلینج اول - نام',0);putLegacy('کلینج دوم','کلینج دوم - کد','کلینج دوم - نام',0);putLegacy('ناخنی','ناخنی - کد','ناخنی - نام',0);
  putLegacy('تست نشتی خشک/اتک','تست نشتی خشک/اتک - اپراتور ۱ - کد','تست نشتی خشک/اتک - اپراتور ۱ - نام',0);putLegacy('تست نشتی خشک/اتک','تست نشتی خشک/اتک - اپراتور ۲ - کد','تست نشتی خشک/اتک - اپراتور ۲ - نام',1);
  putLegacy('تست نشتی غوطه‌وری در آب','تست نشتی غوطه‌وری - اپراتور ۱ - کد','تست نشتی غوطه‌وری - اپراتور ۱ - نام',0);putLegacy('تست نشتی غوطه‌وری در آب','تست نشتی غوطه‌وری - اپراتور ۲ - کد','تست نشتی غوطه‌وری - اپراتور ۲ - نام',1);
  put('تعداد بازرسی‌شده',inspected);schema.defectNames.forEach(name=>put(name,Math.max(0,Number(defs[name])||0)));
  put('جمع کل عیوب',total);put('درصد عیوب',pct);put('زمان ثبت',old?oldValue('زمان ثبت'):new Date());put('آخرین ویرایش',new Date());put('زمان حذف','');put('اپراتورها (JSON)',JSON.stringify(ops));
  if(at)sh.getRange(at,1,1,row.length).setValues([row]);else sh.appendRow(row);
  // پس از هر ثبت یا ویرایش، قالب استاندارد را دوباره روی کل برگه اعمال کن؛ appendRow ممکن است Arial را به ردیف جدید منتقل کند.
  formatReportLayout_(sh);
  return{id,total,percentage:pct*100};
}
function deleteReport(token,id){
  const user=session_(token),ss=SpreadsheetApp.getActive();ensureReportSchemas_();
  const sh=ss.getSheetByName(CFG.REPORTS),ar=ss.getSheetByName(CFG.ARCHIVE),ix=reportSchema_(sh).index;
  if(!sh||!ar)throw new Error('برگه مرجع ثبت یا بایگانی پیدا نشد.');
  const lock=LockService.getScriptLock();if(!lock.tryLock(10000))throw new Error('سامانه هم‌زمان در حال پردازش است؛ چند لحظه بعد دوباره تلاش کنید.');
  try{
    const v=sh.getDataRange().getValues(),arch=ar.getDataRange().getValues();let at=-1;
    for(let i=3;i<v.length;i++)if(String(v[i][ix['شناسه گزارش']])===String(id)){at=i;break;}
    if(at<0)throw new Error('گزارش پیدا نشد.');
    const r=v[at];if(user.role!=='admin'&&r[ix['کاربر ثبت‌کننده']]!==user.username)throw new Error('اجازه حذف این گزارش را ندارید.');
    if(!arch.slice(3).some(x=>String(x[ix['شناسه گزارش']])===String(id))){r[ix['زمان حذف']]=new Date();ar.appendRow(r);}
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
    for(let i=3;i<archived.length;i++)if(String(archived[i][ix['شناسه گزارش']])===String(id)){ai=i;break;}
    if(ai<0)throw new Error('گزارش بایگانی پیدا نشد.');
    if(!live.some((r,i)=>i>=3&&String(r[ix['شناسه گزارش']])===String(id))){const row=archived[ai].slice(0,reportSchema_(ar).headers.length);row[ix['زمان حذف']]='';sh.appendRow(row);}
    ar.deleteRow(ai+1);return true;
  }finally{lock.releaseLock();}
}

function permanentlyDeleteReport(token,id){
 if(session_(token).role!=='admin')throw new Error('فقط مدیر می‌تواند حذف دائمی انجام دهد.');
 const sh=SpreadsheetApp.getActive().getSheetByName(CFG.ARCHIVE);if(!sh)throw new Error('برگه بایگانی پیدا نشد.');
 const ix=reportSchema_(sh).index,v=sh.getDataRange().getValues(),key=String(id);
 for(let i=3;i<v.length;i++)if(String(v[i][ix['شناسه گزارش']])===key){sh.deleteRow(i+1);return true;}
 throw new Error('گزارش بایگانی پیدا نشد.');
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
      const ownerCol=reportSchema_(reportSheet).index['کاربر ثبت‌کننده']+1;const ownerRange=reportSheet.getRange(4,ownerCol,reportSheet.getLastRow()-3,1);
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
  formatReportLayout_(reports);formatReportLayout_(archive);
  repairVisiblePercentColumn_(reports);repairVisiblePercentColumn_(archive);
}

// ترمیم مستقل و قطعی ستون درصد؛ مستقل از تشخیص schema و ستون‌های مخفی
function repairVisiblePercentColumn_(sh){
  if(!sh||sh.getLastRow()<3)return;
  const scanWidth=Math.max(sh.getLastColumn(),60);
  const row1=sh.getRange(1,1,1,scanWidth).getDisplayValues()[0].map(v=>String(v||'').trim());
  const totalIndex=row1.indexOf('جمع کل عیوب');
  if(totalIndex<0)throw new Error('عنوان «جمع کل عیوب» در ردیف اول برگه '+sh.getName()+' پیدا نشد؛ ترمیم متوقف شد.');
  const totalCol=totalIndex+1,percentCol=totalCol+1;
  if(sh.getMaxColumns()<percentCol)sh.insertColumnsAfter(sh.getMaxColumns(),percentCol-sh.getMaxColumns());
  const existing=sh.getRange(1,percentCol,3,1).getDisplayValues().flat().map(x=>String(x||'').trim());
  if(existing.some(x=>REPORT_SYSTEM_HEADERS.includes(x))){
    sh.insertColumnBefore(percentCol);
  }
  const percentRange=sh.getRange(1,percentCol,3,1);
  percentRange.breakApart();percentRange.merge();
  percentRange.setValue('درصد عیوب').setFontFamily('Calibri').setFontSize(11).setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true)
    .setBackground('#24476b').setFontColor('#ffffff');
  sh.showColumns(percentCol);sh.setColumnWidth(percentCol,95);
  const last=sh.getLastRow();
  if(last>=4){
    const defectCount=Math.max(0,totalCol-24),defectHeaders=defectCount?sh.getRange(2,24,1,defectCount).getDisplayValues()[0]:[];
    const values=sh.getRange(4,1,last-3,Math.max(percentCol,9)).getValues();
    const percentages=values.map(row=>{
      let total=0;
      for(let j=0;j<defectHeaders.length;j++)if(String(defectHeaders[j]||'').trim())total+=Number(row[23+j])||0;
      const inspected=Number(row[8])||0;
      return [inspected?total/inspected:0];
    });
    sh.getRange(4,percentCol,percentages.length,1).setValues(percentages).setNumberFormat('0.00%')
      .setHorizontalAlignment('center').setVerticalAlignment('middle');
  }
}
function formatAndRepairReportSheet_(sh){
 if(!sh||sh.getLastRow()<4)return;
 const schema=reportSchema_(sh),ix=schema.index,start=schema.dataStart,last=sh.getLastRow(),width=schema.headers.length,rows=sh.getRange(start,1,last-start+1,width).getValues();
 const base=readBase_(),byCode={};(base.operators||[]).forEach(x=>{byCode[String(x.code||'').trim()]=String(x.title||'').trim();});
 rows.forEach((r,i)=>{r[ix['ردیف']]=i+1;REPORT_OPERATOR_PAIRS.forEach(p=>{const code=String(r[ix[p[1]]]||'').trim();if(code&&byCode[code])r[ix[p[2]]]=byCode[code];});const total=schema.defectNames.reduce((v,n)=>v+(Number(r[ix[n]])||0),0),count=Number(r[ix['تعداد بازرسی‌شده']])||0;r[ix['جمع کل عیوب']]=total;r[ix['درصد عیوب']]=count?total/count:0;});
 sh.getRange(start,1,rows.length,width).setValues(rows);
 ['تعداد بازرسی‌شده','جمع کل عیوب'].concat(schema.defectNames).forEach(n=>sh.getRange(start,ix[n]+1,rows.length,1).setNumberFormat('0'));
 sh.getRange(start,ix['درصد عیوب']+1,rows.length,1).setNumberFormat('0.00%');
}
function formatReportLayout_(sh){
  if(!sh||sh.getLastColumn()<1)return;
  const schema=reportSchema_(sh),ix=schema.index,n=sh.getLastColumn(),last=Math.max(3,sh.getLastRow());
  sh.setRightToLeft(true);
  sh.setFrozenRows(3);
  sh.setRowHeight(1,38);sh.setRowHeight(2,32);sh.setRowHeight(3,30);
  // ستون‌های قابل‌نمایش را از حالت مخفی قدیمی خارج کن؛ سپس فقط ستون‌های سیستمی را مخفی کن.
  sh.showColumns(1,n);
  // استاندارد ثابت خروجی: Calibri، Bold، اندازه 11 برای تمام سلول‌های جدول
  const all=sh.getRange(1,1,last,n);
  all.setFontFamily('Calibri').setFontSize(11).setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setWrap(true);
  const header=sh.getRange(1,1,3,n);
  header.setBorder(true,true,true,true,true,true,'#9fbad0',SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(1,1,1,n).setBackground('#24476b').setFontColor('#ffffff');
  sh.getRange(2,1,1,n).setBackground('#d7e8f5').setFontColor('#17324d');
  sh.getRange(3,1,1,n).setBackground('#edf3f8').setFontColor('#17324d');
  if(last>=4){
    sh.getRange(4,1,last-3,n)
      .setBorder(true,true,true,true,true,true,'#d7dee7',SpreadsheetApp.BorderStyle.SOLID);
    sh.setRowHeights(4,last-3,28);
  }
  const widths={1:55,2:100,3:82,4:125,5:75,6:78,7:105,8:145,9:115};
  Object.keys(widths).forEach(k=>sh.setColumnWidth(Number(k),widths[k]));
  let c=10;
  for(let i=0;i<7;i++){sh.setColumnWidth(c,65);sh.setColumnWidth(c+1,118);c+=2;}
  schema.defectNames.forEach(()=>{sh.setColumnWidth(c,92);c++;});
  if(ix['جمع کل عیوب']!==undefined)sh.setColumnWidth(ix['جمع کل عیوب']+1,100);
  if(ix['درصد عیوب']!==undefined)sh.setColumnWidth(ix['درصد عیوب']+1,95);
  const firstSystemCol=ix['شناسه گزارش']!==undefined?ix['شناسه گزارش']+1:0;
  if(firstSystemCol>0&&n>=firstSystemCol)sh.hideColumns(firstSystemCol,n-firstSystemCol+1);
  if(last>=4){
    ['تعداد بازرسی‌شده','جمع کل عیوب'].concat(schema.defectNames).forEach(name=>{
      if(ix[name]!==undefined)sh.getRange(4,ix[name]+1,last-3,1).setNumberFormat('#,##0');
    });
    if(ix['درصد عیوب']!==undefined)sh.getRange(4,ix['درصد عیوب']+1,last-3,1).setNumberFormat('0.00%');
    if(ix['تاریخ شمسی']!==undefined)sh.getRange(4,ix['تاریخ شمسی']+1,last-3,1).setNumberFormat('@');
  }
}
function ensureOneReportSchema_(sh,baseNames){
 const oldGrouped=sh.getLastRow()>=3&&sh.getRange(1,1).getDisplayValue()==='ردیف',oldSchema=oldGrouped?reportSchema_(sh):null;
 // افزودن ستون مخفی JSON اپراتورها بدون بازسازی یا پاک‌کردن شیت و بدون جابه‌جایی داده‌های قبلی.
 if(oldGrouped&&oldSchema&&!sh.getRange(3,1,1,Math.max(1,sh.getLastColumn())).getDisplayValues()[0].includes('اپراتورها (JSON)')){const lastCol=Math.max(1,sh.getLastColumn());sh.insertColumnAfter(lastCol);sh.getRange(3,lastCol+1).setValue('اپراتورها (JSON)');}
 const oldWidth=Math.max(1,sh.getLastColumn()),oldHeaders=oldGrouped?oldSchema.headers:sh.getRange(1,1,1,oldWidth).getDisplayValues()[0].map(x=>String(x||'').trim()),oldIndex={};
 oldHeaders.forEach((h,i)=>{if(h)oldIndex[h]=i;});
 const oldStart=oldGrouped?4:2,oldRows=sh.getLastRow()>=oldStart?sh.getRange(oldStart,1,sh.getLastRow()-oldStart+1,oldHeaders.length).getValues():[];
 const names=[];oldHeaders.forEach(n=>{if(n&&!REPORT_CORE_HEADERS.includes(n)&&!REPORT_TAIL_HEADERS.includes(n)&&!REPORT_SYSTEM_HEADERS.includes(n)&&!REPORT_MAIN_HEADERS.includes(n)&&!REPORT_OPERATOR_PAIRS.some(p=>p[1]===n||p[2]===n)&&n!=='ردیف'&&n!=='شناسه کاربر ثبت‌کننده'&&n!=='عیوب (JSON)'&&!names.includes(n))names.push(n==='دفرگی'?'دفرمگی':n);});
 baseNames.forEach(n=>{if(n&&!names.includes(n))names.push(n);});
 const headers=REPORT_MAIN_HEADERS.concat(REPORT_OPERATOR_PAIRS.flatMap(p=>[p[1],p[2]]),names,['جمع کل عیوب','درصد عیوب'],REPORT_SYSTEM_HEADERS),rows=[];
 const same=oldGrouped&&oldHeaders.length===headers.length&&headers.every((h,i)=>oldHeaders[i]===h);
 const expectedTotalCol=REPORT_MAIN_HEADERS.length+REPORT_OPERATOR_PAIRS.length*2+names.length+1;
  const expectedPercentCol=expectedTotalCol+1;
  const totalHeaderCorrect=sh.getRange(1,expectedTotalCol).getDisplayValue()==='جمع کل عیوب';
  const layoutCorrect=same&&totalHeaderCorrect&&sh.getRange(1,expectedPercentCol).getDisplayValue()==='درصد عیوب';
 if(layoutCorrect)return;

 // اگر ستون جمع کل به‌طور کامل حذف شده باشد، آن را همراه درصد پس از محدوده عیوب بازسازی کن.
 const actualRow1=sh.getRange(1,1,1,Math.max(sh.getLastColumn(),60)).getDisplayValues()[0].map(x=>String(x||'').trim());
 const totalReallyExists=actualRow1.includes('جمع کل عیوب');
 if(oldGrouped&&!totalReallyExists&&oldSchema){
   const oldDefects=oldSchema.defectNames||[];
   const addedNames=names.filter(name=>!oldDefects.includes(name));
   const onlyAdditions=oldDefects.every(name=>names.includes(name));
   if(onlyAdditions){
     const defectEnd=oldSchema.defectEnd||23;
     const insertAt=defectEnd+1;
     const count=addedNames.length+2;
     sh.insertColumnsBefore(insertAt,count);
     addedNames.forEach((name,i)=>{
       sh.getRange(2,insertAt+i).setValue(name);
       sh.getRange(3,insertAt+i).setValue('تعداد');
       if(sh.getLastRow()>=4)sh.getRange(4,insertAt+i,sh.getLastRow()-3,1).setValue(0);
     });
     const totalCol=insertAt+addedNames.length,percentCol=totalCol+1;
     [totalCol,percentCol].forEach((col)=>{
       const rg=sh.getRange(1,col,3,1);rg.breakApart();rg.merge();
     });
     sh.getRange(1,totalCol).setValue('جمع کل عیوب');
     sh.getRange(1,percentCol).setValue('درصد عیوب');
     const newDefectEnd=totalCol-1;
     const defectGroup=sh.getRange(1,24,1,newDefectEnd-23);
     defectGroup.breakApart();defectGroup.merge();defectGroup.setValue('اطلاعات عیوب');
     const last=sh.getLastRow();
     if(last>=4){
       const defectValues=sh.getRange(4,24,last-3,newDefectEnd-23).getValues();
       const inspected=sh.getRange(4,9,last-3,1).getValues();
       const totals=defectValues.map(row=>[row.reduce((a,v)=>a+(Number(v)||0),0)]);
       sh.getRange(4,totalCol,totals.length,1).setValues(totals);
       sh.getRange(4,percentCol,totals.length,1).setValues(totals.map((v,i)=>[Number(inspected[i][0])?v[0]/Number(inspected[i][0]):0]));
     }
     return;
   }
 }
 // افزودن نوع عیب جدید به ساختار موجود، بدون پاک‌کردن و بازسازی کل برگه
 if(oldGrouped&&oldSchema&&oldSchema.index['جمع کل عیوب']!==undefined){
   const oldDefects=oldSchema.defectNames||[];
   const addedNames=names.filter(name=>!oldDefects.includes(name));
   const onlyAdditions=oldDefects.every(name=>names.includes(name));
   if(addedNames.length&&onlyAdditions){
     let totalCol=oldSchema.index['جمع کل عیوب']+1;
     const lastRow=sh.getLastRow();
     addedNames.forEach(name=>{
       sh.insertColumnBefore(totalCol);
       sh.getRange(2,totalCol).setValue(name);
       sh.getRange(3,totalCol).setValue('تعداد');
       if(lastRow>=4)sh.getRange(4,totalCol,lastRow-3,1).setValue(0);
       totalCol++;
     });
     const groupTitle=String(sh.getRange(1,24).getDisplayValue()||'اطلاعات عیوب');
     const defectGroup=sh.getRange(1,24,1,totalCol-24);
     defectGroup.breakApart();
     defectGroup.merge();
     defectGroup.setValue(groupTitle);
     return;
   }
 }
 // ستون درصد باید واقعاً پیش از ستون‌های سیستمی درج شود؛
 // اگر ستون بعدی داده دارد، آن را جابه‌جا می‌کنیم تا هیچ شناسه‌ای بازنویسی نشود.
 if(same&&totalHeaderCorrect){
   const candidate=sh.getRange(1,expectedPercentCol,3,1).getDisplayValues().flat().map(x=>String(x||'').trim());
   const lastRow=sh.getLastRow();
   const hasData=lastRow>=4&&sh.getRange(4,expectedPercentCol,lastRow-3,1).getValues().some(r=>r[0]!==''&&r[0]!==null);
   const hasSystemHeader=candidate.some(x=>REPORT_SYSTEM_HEADERS.includes(x));
   if(hasData||hasSystemHeader) sh.insertColumnBefore(expectedPercentCol);
   const percentHeader=sh.getRange(1,expectedPercentCol,3,1);
   percentHeader.breakApart();
   percentHeader.merge();
   percentHeader.setValue('درصد عیوب').setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
   return;
 }
 oldRows.forEach(old=>{if(oldIndex['شناسه گزارش']===undefined||!old[oldIndex['شناسه گزارش']])return;const row=new Array(headers.length).fill('');headers.forEach((h,i)=>{if(h==='ردیف')row[i]=rows.length+1;else if(oldIndex[h]!==undefined)row[i]=old[oldIndex[h]];});const j=oldIndex['عیوب (JSON)'];if(j!==undefined&&old[j]){let obj={};try{obj=normalizeDefects_(JSON.parse(old[j]));}catch(e){throw new Error('اطلاعات عیوب قابل خواندن نیست؛ ساختار بدون تغییر باقی ماند.');}names.forEach(n=>{if(!row[headers.indexOf(n)])row[headers.indexOf(n)]=Number(obj[n])||0;});}const total=names.reduce((a,n)=>a+(Number(row[headers.indexOf(n)])||0),0),count=Number(row[headers.indexOf('تعداد بازرسی‌شده')])||0;row[headers.indexOf('جمع کل عیوب')]=total;row[headers.indexOf('درصد عیوب')]=count?total/count:0;rows.push(row);});
 sh.setFrozenRows(0);sh.getDataRange().breakApart();sh.clear();const n=headers.length,top=new Array(n).fill(''),mid=new Array(n).fill(''),low=new Array(n).fill('');
 ['ردیف','تاریخ','کد بازرس','نام بازرس','شیفت','خط بازرسی','مشتری','محصول','تعداد بازرسی‌شده'].forEach((x,i)=>top[i]=x);
 let c=9;[['کلینج اول',1],['کلینج دوم',1],['ناخنی',1],['تست نشتی خشک/اتک',2],['تست نشتی غوطه‌وری در آب',2]].forEach(([name,count])=>{top[c]=name;for(let k=0;k<count;k++){if(count===2)mid[c+k*2]='اپراتور '+(k+1);else mid[c]='اپراتور';low[c+k*2]='کد';low[c+k*2+1]='نام';}c+=count*2;});
 const operatorEnd=c;
 if(names.length){top[c]='اطلاعات عیوب';names.forEach((x,k)=>{mid[c+k]=x;low[c+k]='تعداد';});c+=names.length;}
 const totalCol=c,percentCol=c+1,systemStart=c+2;
 top[totalCol]='جمع کل عیوب';top[percentCol]='درصد عیوب';REPORT_SYSTEM_HEADERS.forEach((x,k)=>low[systemStart+k]=x);
 sh.getRange(1,1,3,n).setValues([top,mid,low]);
 for(let k=1;k<=9;k++)sh.getRange(1,k,3,1).merge();
 let mergeCol=10;[1,1,1,2,2].forEach(count=>{sh.getRange(1,mergeCol,1,count*2).merge();if(count===2){sh.getRange(2,mergeCol,1,2).merge();sh.getRange(2,mergeCol+2,1,2).merge();}else{sh.getRange(2,mergeCol,1,2).merge();}mergeCol+=count*2;});
 if(names.length)sh.getRange(1,operatorEnd+1,1,names.length).merge();
 sh.getRange(1,totalCol+1,3,1).merge();sh.getRange(1,percentCol+1,3,1).merge();
 if(n>systemStart)sh.hideColumns(systemStart+1,n-systemStart);
 sh.setFrozenRows(3);sh.setRightToLeft(true);sh.setRowHeights(1,3,30);sh.getRange(1,1,3,n).setFontWeight('bold').setWrap(true).setHorizontalAlignment('center').setVerticalAlignment('middle').setBackground('#d9eaf7');
 if(rows.length)sh.getRange(4,1,rows.length,n).setValues(rows);
}
function reportSchema_(sh){
 const grouped=sh.getLastRow()>=3&&sh.getRange(1,1).getDisplayValue()==='ردیف';
 if(!grouped){
  const headers=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(x=>String(x||'').trim()),index={};
  headers.forEach((n,i)=>{if(n)index[n]=i;});
  const defectNames=headers.filter(n=>n&&!REPORT_CORE_HEADERS.includes(n)&&!REPORT_TAIL_HEADERS.includes(n)&&n!=='عیوب (JSON)'&&n!=='شناسه کاربر ثبت‌کننده');
  return{headers,index,defectNames,dataStart:2};
 }
 // ابتدا عنوان واقعی جمع کل را پیدا کن؛ اگر حذف شده، از محدوده ادغام‌شده «اطلاعات عیوب» کمک بگیر.
 const scanWidth=Math.max(sh.getLastColumn(),60);
 const row1=sh.getRange(1,1,1,scanWidth).getDisplayValues()[0].map(x=>String(x||'').trim());
 let totalCol=row1.indexOf('جمع کل عیوب')+1;
 let defectStart=24,defectEnd=23;
 if(totalCol>=24){
   defectEnd=totalCol-1;
 }else{
   const merged=sh.getRange(1,1,1,scanWidth).getMergedRanges();
   const defectGroup=merged.find(r=>r.getColumn()===24&&String(r.getCell(1,1).getDisplayValue()).trim()==='اطلاعات عیوب');
   if(defectGroup)defectEnd=defectGroup.getLastColumn();
   else{
     // جایگزین برای زمانی که ادغام هم از بین رفته باشد: عنوان‌های ردیف دوم از ستون ۲۴ خوانده می‌شوند.
     let c=24;
     while(c<=scanWidth){
       const v=String(sh.getRange(2,c).getDisplayValue()||'').trim();
       if(!v||REPORT_TAIL_HEADERS.includes(v)||REPORT_SYSTEM_HEADERS.includes(v))break;
       c++;
     }
     defectEnd=c-1;
   }
 }
 const defectWidth=Math.max(0,defectEnd-defectStart+1);
 const defectNames=defectWidth?sh.getRange(2,defectStart,1,defectWidth).getDisplayValues()[0].map(x=>String(x||'').trim()).filter(Boolean):[];
 const headers=REPORT_MAIN_HEADERS.concat(REPORT_OPERATOR_PAIRS.flatMap(p=>[p[1],p[2]]),defectNames,['جمع کل عیوب','درصد عیوب'],REPORT_SYSTEM_HEADERS),index={};
 headers.forEach((n,i)=>{if(n)index[n]=i;});
 return{headers,index,defectNames,dataStart:4,defectStart,defectEnd,totalCol:totalCol||defectEnd+1};
}
function readReports_(sh,user,archived){
 if(!sh||sh.getLastRow()<4)return[];const schema=reportSchema_(sh),ix=schema.index,values=sh.getDataRange().getValues(),out=[];
 for(let i=schema.dataStart-1;i<values.length;i++){const r=values[i];if(!r[ix['شناسه گزارش']])continue;if(!archived&&r[ix['زمان حذف']])continue;
 const defects={};schema.defectNames.forEach(n=>defects[n]=Math.max(0,Number(r[ix[n]])||0));const inspectedCount=Number(r[ix['تعداد بازرسی‌شده']])||0,total=Object.values(defects).reduce((a,b)=>a+(Number(b)||0),0),percentage=inspectedCount?total/inspectedCount*100:0;
 const legacy={'کلینج اول':[r[ix['کلینج اول - کد']]],'کلینج دوم':[r[ix['کلینج دوم - کد']]],'ناخنی':[r[ix['ناخنی - کد']]],'تست نشتی خشک/اتک':[r[ix['تست نشتی خشک/اتک - اپراتور ۱ - کد']],r[ix['تست نشتی خشک/اتک - اپراتور ۲ - کد']]],'تست نشتی غوطه‌وری در آب':[r[ix['تست نشتی غوطه‌وری - اپراتور ۱ - کد']],r[ix['تست نشتی غوطه‌وری - اپراتور ۲ - کد']] ]};let operators={...legacy};const raw=String(r[ix['اپراتورها (JSON)']]||'');if(raw){let parsed;try{parsed=JSON.parse(raw);}catch(e){throw new Error('اطلاعات اپراتورهای گزارش با شناسه «'+r[ix['شناسه گزارش']]+'» قابل خواندن نیست؛ برای جلوگیری از نمایش ناقص، گزارش بارگذاری نشد.');}if(parsed&&typeof parsed==='object'&&!Array.isArray(parsed)){Object.keys(legacy).forEach(stage=>{const value=parsed[stage];if(Array.isArray(value))operators[stage]=value;else if(value!==undefined&&value!==null&&value!=='')operators[stage]=[String(value)];});}}Object.keys(operators).forEach(k=>{operators[k]=(Array.isArray(operators[k])?operators[k]:[operators[k]]).map(v=>String(v||'').trim()).filter(Boolean);});
 out.push({id:r[ix['شناسه گزارش']],owner:r[ix['کاربر ثبت‌کننده']],inspectorCode:r[ix['کد بازرس']],inspectorName:r[ix['نام بازرس']],date:r[ix['تاریخ شمسی']],dateISO:r[ix['تاریخ میلادی ISO']],shift:r[ix['شیفت کاری']],line:r[ix['خط بازرسی']],customer:r[ix['نام مشتری']],product:r[ix['نام محصول']],operators,inspectedCount,defects,total,percentage,createdAt:r[ix['زمان ثبت']],deletedAt:r[ix['زمان حذف']]});
 }return out;
}
function stats_(rows){return{count:rows.length,inspected:rows.reduce((a,r)=>a+(Number(r.inspectedCount)||0),0),defects:rows.reduce((a,r)=>a+(Number(r.total)||0),0)};}
function saveSession_(token,user){const props=PropertiesService.getScriptProperties(),now=Date.now(),all=props.getProperties();Object.keys(all).forEach(function(k){if(k.indexOf('sess_')===0){try{const x=JSON.parse(all[k]);if(!x.expiresAt||x.expiresAt<=now)props.deleteProperty(k);}catch(e){props.deleteProperty(k);}}});props.setProperty('sess_'+token,JSON.stringify({user:user,expiresAt:now+CFG.SESSION_SECONDS*1000}));}
function session_(token){if(!token||typeof token!=='string')throw new Error('نشست ورود ارسال نشده است؛ لطفاً دوباره وارد شوید.');const props=PropertiesService.getScriptProperties(),key='sess_'+token;let raw=props.getProperty(key),record=null;if(raw){try{record=JSON.parse(raw);}catch(e){props.deleteProperty(key);throw new Error('اطلاعات نشست خراب است؛ لطفاً دوباره وارد شوید.');}}else{const legacy=CacheService.getScriptCache().get(key);if(legacy){try{record={user:JSON.parse(legacy),expiresAt:Date.now()+CFG.SESSION_SECONDS*1000};}catch(e){throw new Error('اطلاعات نشست خراب است؛ لطفاً دوباره وارد شوید.');}}}if(!record||!record.user||!record.user.username||Number(record.expiresAt)<=Date.now()){props.deleteProperty(key);CacheService.getScriptCache().remove(key);throw new Error('نشست منقضی شده است؛ دوباره وارد شوید.');}let user=record.user;const users=SpreadsheetApp.getActive().getSheetByName(CFG.USERS);if(!users)throw new Error('برگه کاربران پیدا نشد.');const rows=users.getDataRange().getValues();let current=null;for(let i=1;i<rows.length;i++){if(String(rows[i][0]).trim()===String(user.username).trim()){current=rows[i];break;}}if(!current||!isUserActive_(current[5])){props.deleteProperty(key);CacheService.getScriptCache().remove(key);throw new Error('دسترسی این حساب غیرفعال شده است؛ دوباره با مدیر سامانه تماس بگیرید.');}user.role=normalizeRole_(current[2]);user.displayName=String(current[1]||user.username);user.inspectorCode=String(current[6]||'');props.setProperty(key,JSON.stringify({user:user,expiresAt:Date.now()+CFG.SESSION_SECONDS*1000}));return user;}
function hash_(p,s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s)+'|'+String(p),Utilities.Charset.UTF_8).map(b=>(b+256).toString(16).slice(-2)).join('');}
function jalaliToIso_(s){const v=String(s||'').replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d)).replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d)).trim();const m=v.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);if(!m)throw new Error('تاریخ شمسی را از تقویم انتخاب کنید.');const jy=Number(m[1]),jm=Number(m[2]),jd=Number(m[3]);if(jy<1200||jy>1600||jm<1||jm>12||jd<1||jd>31)throw new Error('تاریخ شمسی نامعتبر است.');const g=jalaliToGregorian_(jy,jm,jd);return Utilities.formatDate(new Date(Date.UTC(g.gy,g.gm-1,g.gd)),'GMT','yyyy-MM-dd');}
function jalaliToGregorian_(jy,jm,jd){const fmt=new Intl.DateTimeFormat('en-US-u-ca-persian-nu-latn',{timeZone:'UTC',year:'numeric',month:'numeric',day:'numeric'});const start=Date.UTC(jy+621,2,19),end=Date.UTC(jy+622,3,2);for(let t=start;t<=end;t+=86400000){const d=new Date(t),parts={};fmt.formatToParts(d).forEach(p=>{if(p.type==='year'||p.type==='month'||p.type==='day')parts[p.type]=Number(p.value);});if(parts.year===jy&&parts.month===jm&&parts.day===jd)return{gy:d.getUTCFullYear(),gm:d.getUTCMonth()+1,gd:d.getUTCDate()};}throw new Error('این روز در تقویم شمسی وجود ندارد.');}

function runSetupProject(){return setupProject_();}
