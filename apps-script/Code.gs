/** سامانه گزارش بازرسان ویژه - نسخه بازطراحی جامع */
const CFG={REPORTS:'مرجع ثبت',USERS:'کاربران',ARCHIVE:'بایگانی',BASE:'اطلاعات پایه',SESSION_SECONDS:21600};
const REPORT_CORE_HEADERS=['شناسه گزارش','کاربر ثبت‌کننده','کد بازرس','نام بازرس','تاریخ شمسی','تاریخ میلادی ISO','شیفت کاری','خط بازرسی','نام مشتری','نام محصول','کلینج اول - کد','کلینج اول - نام','کلینج دوم - کد','کلینج دوم - نام','ناخنی - کد','ناخنی - نام','تست نشتی خشک/اتک - اپراتور ۱ - کد','تست نشتی خشک/اتک - اپراتور ۱ - نام','تست نشتی خشک/اتک - اپراتور ۲ - کد','تست نشتی خشک/اتک - اپراتور ۲ - نام','تست نشتی غوطه‌وری - اپراتور ۱ - کد','تست نشتی غوطه‌وری - اپراتور ۱ - نام','تست نشتی غوطه‌وری - اپراتور ۲ - کد','تست نشتی غوطه‌وری - اپراتور ۲ - نام','تعداد بازرسی‌شده'];
const REPORT_TAIL_HEADERS=['جمع کل عیوب','درصد عیوب','زمان ثبت','آخرین ویرایش','زمان حذف'];
const REPORT_OPERATOR_PAIRS=[['کلینج اول','کلینج اول - کد','کلینج اول - نام'],['کلینج دوم','کلینج دوم - کد','کلینج دوم - نام'],['ناخنی','ناخنی - کد','ناخنی - نام'],['تست نشتی خشک/اتک','تست نشتی خشک/اتک - اپراتور ۱ - کد','تست نشتی خشک/اتک - اپراتور ۱ - نام'],['تست نشتی خشک/اتک','تست نشتی خشک/اتک - اپراتور ۲ - کد','تست نشتی خشک/اتک - اپراتور ۲ - نام'],['تست نشتی غوطه‌وری در آب','تست نشتی غوطه‌وری - اپراتور ۱ - کد','تست نشتی غوطه‌وری - اپراتور ۱ - نام'],['تست نشتی غوطه‌وری در آب','تست نشتی غوطه‌وری - اپراتور ۲ - کد','تست نشتی غوطه‌وری - اپراتور ۲ - نام']];
const REPORT_MAIN_HEADERS=['ردیف','تاریخ شمسی','کد بازرس','نام بازرس','شیفت کاری','خط بازرسی','نام مشتری','نام محصول','تعداد بازرسی‌شده'];
const REPORT_SYSTEM_HEADERS=['شناسه گزارش','کاربر ثبت‌کننده','تاریخ میلادی ISO','زمان ثبت','آخرین ویرایش','زمان حذف','اپراتورها (JSON)'];
const UH=['نام کاربری','نام نمایشی','نقش','نمک رمز','هش رمز','فعال','کد بازرس','عکس پروفایل'];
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
    deleteInspectorUser:deleteInspectorUser,
    setUserProfilePhoto:setUserProfilePhoto,
    requestReportEdit:requestReportEdit,
    reviewReportEditRequest:reviewReportEditRequest
  };
  // Optional modular API: legacy endpoints continue working before ModuleService.gs is installed.
  if(typeof getModuleRegistry==='function'){
    allowed.getModuleRegistry=getModuleRegistry;
    allowed.getModuleAppData=getModuleAppData;
    allowed.migrateLegacyModulePermissions=migrateLegacyModulePermissions;
    allowed.getUserModulePermissions=getUserModulePermissions;
    allowed.setUserModulePermissions=setUserModulePermissions;
    allowed.getModuleBaseData=getModuleBaseData;
    allowed.saveModuleBaseData=saveModuleBaseData;
    allowed.listModuleRecords=listModuleRecords;
    allowed.saveModuleRecord=saveModuleRecord;
    allowed.deleteModuleRecord=deleteModuleRecord;
    allowed.restoreModuleRecord=restoreModuleRecord;
    allowed.initializeModuleStorage=initializeModuleStorage;
  }
  action=String(action||'');
  if(!Object.prototype.hasOwnProperty.call(allowed,action)) throw new Error('عملیات درخواستی مجاز نیست.');
  if(!Array.isArray(args)) args=[];
  return allowed[action].apply(null,args);
}
const EDIT_REQUEST_SHEET='درخواست‌های ویرایش',EDIT_AUDIT_SHEET='تاریخچه ویرایش';
const EDIT_REQUEST_HEADERS=['شناسه درخواست','شناسه گزارش','نام کاربری درخواست‌کننده','نام بازرس','زمان درخواست','دلیل درخواست','وضعیت','بررسی‌کننده','زمان بررسی','یادداشت مدیر','مهلت مجوز ویرایش'];
const EDIT_AUDIT_HEADERS=['زمان رویداد','شناسه گزارش','شناسه درخواست','نام کاربری','نقش','نوع رویداد','شرح','اطلاعات قبل','اطلاعات بعد'];
function ensureEditWorkflowSheets_(){const ss=SpreadsheetApp.getActive();ensureSupport_(ss,EDIT_REQUEST_SHEET,EDIT_REQUEST_HEADERS);ensureSupport_(ss,EDIT_AUDIT_SHEET,EDIT_AUDIT_HEADERS);[EDIT_REQUEST_SHEET,EDIT_AUDIT_SHEET].forEach(n=>{const s=ss.getSheetByName(n);s.setRightToLeft(true);s.setFrozenRows(1);s.getRange(1,1,1,s.getLastColumn()).setFontWeight('bold').setWrap(true);});}
function reportRowById_(id){const sh=SpreadsheetApp.getActive().getSheetByName(CFG.REPORTS);if(!sh)throw new Error('برگه مرجع ثبت پیدا نشد.');const schema=reportSchema_(sh),ix=schema.index,last=sh.getLastRow();if(last<schema.dataStart)return null;const ids=sh.getRange(schema.dataStart,ix['شناسه گزارش']+1,last-schema.dataStart+1,1).getDisplayValues();for(let i=0;i<ids.length;i++)if(String(ids[i][0])===String(id)){const row=schema.dataStart+i,values=sh.getRange(row,1,1,schema.headers.length).getValues()[0];return{sheet:sh,schema,row,values};}return null;}
function editRequestRowsForUser_(u){ensureEditWorkflowSheets_();const v=SpreadsheetApp.getActive().getSheetByName(EDIT_REQUEST_SHEET).getDataRange().getValues(),out=[];for(let i=1;i<v.length;i++){const r=v[i];if(!r[0]||(u.role!=='admin'&&String(r[2])!==String(u.username)))continue;const iso=x=>x instanceof Date?x.toISOString():String(x||'');out.push({id:String(r[0]),reportId:String(r[1]),username:String(r[2]),displayName:String(r[3]),requestedAt:iso(r[4]),reason:String(r[5]||''),status:String(r[6]||''),reviewer:String(r[7]||''),reviewedAt:iso(r[8]),note:String(r[9]||''),grantUntil:iso(r[10])});}return out.reverse();}
function editAuditRowsForUser_(u){if(u.role!=='admin')return[];ensureEditWorkflowSheets_();const sh=SpreadsheetApp.getActive().getSheetByName(EDIT_AUDIT_SHEET),v=sh.getDataRange().getValues(),out=[];for(let i=Math.max(1,v.length-200);i<v.length;i++){const r=v[i];if(!r[0])continue;out.push({at:r[0] instanceof Date?r[0].toISOString():String(r[0]||''),reportId:String(r[1]||''),requestId:String(r[2]||''),username:String(r[3]||''),role:String(r[4]||''),type:String(r[5]||''),description:String(r[6]||'')});}return out.reverse();}
function appendEditAudit_(e){ensureEditWorkflowSheets_();SpreadsheetApp.getActive().getSheetByName(EDIT_AUDIT_SHEET).appendRow([new Date(),String(e.reportId||''),String(e.requestId||''),String(e.username||''),String(e.role||''),String(e.type||''),String(e.description||''),JSON.stringify(e.before||{}),JSON.stringify(e.after||{})]);}
function requestReportEdit(token,reportId,reason){const u=session_(token);if(u.role==='admin')throw new Error('مدیر سامانه نیازی به ثبت درخواست ویرایش ندارد.');reason=String(reason||'').trim();if(reason.length<8)throw new Error('دلیل درخواست باید حداقل ۸ نویسه باشد.');ensureEditWorkflowSheets_();const lock=LockService.getScriptLock();if(!lock.tryLock(10000))throw new Error('سامانه مشغول است؛ دوباره تلاش کنید.');try{const f=reportRowById_(reportId);if(!f)throw new Error('گزارش پیدا نشد.');const ix=f.schema.index;if(String(f.values[ix['کاربر ثبت‌کننده']])!==String(u.username))throw new Error('فقط صاحب گزارش می‌تواند درخواست ثبت کند.');if(f.values[ix['زمان حذف']])throw new Error('گزارش بایگانی‌شده قابل درخواست ویرایش نیست.');const c=f.values[ix['زمان ثبت']],ms=c instanceof Date?c.getTime():Date.parse(c);if(!Number.isFinite(ms)||Date.now()-ms<3600000)throw new Error('هنوز مهلت ویرایش مستقیم یک‌ساعته تمام نشده است.');const sh=SpreadsheetApp.getActive().getSheetByName(EDIT_REQUEST_SHEET),rows=sh.getDataRange().getValues();for(let i=1;i<rows.length;i++)if(String(rows[i][1])===String(reportId)&&String(rows[i][2])===String(u.username)&&String(rows[i][6])==='در انتظار')throw new Error('برای این گزارش درخواست در انتظار بررسی دارید.');const id=Utilities.getUuid();sh.appendRow([id,String(reportId),u.username,u.displayName||u.username,new Date(),reason,'در انتظار','','','','']);appendEditAudit_({reportId,requestId:id,username:u.username,role:u.role,type:'ثبت درخواست',description:reason});return{id,status:'در انتظار'};}finally{lock.releaseLock();}}
function reviewReportEditRequest(token,requestId,decision,note){const u=session_(token);if(u.role!=='admin')throw new Error('فقط مدیر سامانه مجاز به بررسی درخواست‌هاست.');if(!['تأیید','رد'].includes(String(decision)))throw new Error('تصمیم بررسی معتبر نیست.');note=String(note||'').trim();if(decision==='رد'&&note.length<3)throw new Error('برای رد درخواست، علت را وارد کنید.');ensureEditWorkflowSheets_();const lock=LockService.getScriptLock();if(!lock.tryLock(10000))throw new Error('سامانه مشغول است؛ دوباره تلاش کنید.');try{const sh=SpreadsheetApp.getActive().getSheetByName(EDIT_REQUEST_SHEET),v=sh.getDataRange().getValues();let row=0,r;for(let i=1;i<v.length;i++)if(String(v[i][0])===String(requestId)){row=i+1;r=v[i];break;}if(!row)throw new Error('درخواست پیدا نشد.');if(String(r[6])!=='در انتظار')throw new Error('این درخواست قبلاً بررسی شده است.');const grant=decision==='تأیید'?new Date(Date.now()+30*60000):'';sh.getRange(row,7,1,5).setValues([[decision==='تأیید'?'تأیید شد':'رد شد',u.username,new Date(),note,grant]]);appendEditAudit_({reportId:r[1],requestId,username:u.username,role:u.role,type:decision==='تأیید'?'تأیید درخواست':'رد درخواست',description:note});return{status:decision==='تأیید'?'تأیید شد':'رد شد'};}finally{lock.releaseLock();}}
function approvedEditGrant_(u,id){ensureEditWorkflowSheets_();const sh=SpreadsheetApp.getActive().getSheetByName(EDIT_REQUEST_SHEET),v=sh.getDataRange().getValues();for(let i=v.length-1;i>=1;i--){const r=v[i],until=r[10] instanceof Date?r[10].getTime():Date.parse(r[10]);if(String(r[1])===String(id)&&String(r[2])===String(u.username)&&String(r[6])==='تأیید شد'&&Number.isFinite(until)&&until>=Date.now())return{sheet:sh,row:i+1,id:String(r[0])};}return null;}
function setupProject_(){
  const ss=SpreadsheetApp.getActive();
  ensureSupport_(ss,CFG.USERS,UH);
  ensureSupport_(ss,CFG.ARCHIVE,REPORT_CORE_HEADERS.concat(REPORT_TAIL_HEADERS));
  if(!ss.getSheetByName(CFG.BASE))throw new Error('برگه اطلاعات پایه پیدا نشد. ابتدا فایل اکسل اصلی را وارد کنید.');
  ensureBaseHeaders_();ensureReportSchemas_();ensureEditWorkflowSheets_();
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
  const s=(iso instanceof Date)?Utilities.formatDate(iso,'GMT','yyyy-MM-dd'):String(iso||'').trim();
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
function findUserRowWithIndex_(sh,username){if(!sh)return null;const last=sh.getLastRow();if(last<2)return null;const width=Math.max(7,sh.getLastColumn()),rows=sh.getRange(2,1,last-1,width).getValues(),target=String(username||'').trim();for(let i=0;i<rows.length;i++)if(String(rows[i][0]||'').trim()===target)return{values:rows[i],row:i+2};return null;}
function findUserRowByUsername_(sh,username){const found=findUserRowWithIndex_(sh,username);return found?found.values:null;}
function login(username,password){
  const started=Date.now(),timing={};let mark=Date.now();
  const sh=SpreadsheetApp.getActive().getSheetByName(CFG.USERS);if(!sh)throw new Error('برگه کاربران پیدا نشد.');
  const found=findUserRowWithIndex_(sh,username),u=found&&found.values;timing.userLookupMs=Date.now()-mark;mark=Date.now();
  const active=u&&isUserActive_(u[5]);if(!u||!active)throw new Error('نام کاربری یا رمز عبور صحیح نیست.');
  const role=normalizeRole_(u[2]);if(role==='inspector'&&!/^\d{4}$/.test(String(password||'')))throw new Error('رمز بازرس باید دقیقاً ۴ رقم عددی باشد.');
  if(hash_(password,u[3])!==String(u[4]).trim())throw new Error('نام کاربری یا رمز عبور صحیح نیست.');
  const token=Utilities.getUuid()+Utilities.getUuid(),obj={username:u[0],displayName:u[1],role:role,inspectorCode:String(u[6]||''),profilePhoto:String(u[7]||''),userRow:found.row};
  clearLegacySessionProperties_();
  saveSession_(token,obj);timing.sessionWriteMs=Date.now()-mark;mark=Date.now();
  const appData=getAppDataForUser_(obj);timing.appDataMs=Date.now()-mark;
  timing.serverTotalMs=Date.now()-started;appData._timing={...(appData._timing||{}),...timing};
  return{token,displayName:obj.displayName,role:obj.role,appData:appData};
}
// Endpoint اختصاصی نسخه ۲؛ برای جلوگیری از تداخل احتمالی با تابع هم‌نام در فایل‌های قدیمی پروژه
function getAppDataV2_20261207(token){
  return getAppDataForUser_(session_(token));
}
function getAppDataForUser_(user){
  const started=Date.now(),timing={};let mark=Date.now();
  const ss=SpreadsheetApp.getActive();
  if(!ss)throw new Error('به فایل Google Sheets متصل نشد؛ پروژه را از داخل همان فایل شیت باز کنید.');
  const base=readBase_();timing.baseReadMs=Date.now()-mark;mark=Date.now();
  const reports=readReports_(ss.getSheetByName(CFG.REPORTS),user,false);timing.reportsReadMs=Date.now()-mark;mark=Date.now();
  const archived=user.role==='admin'?readReports_(ss.getSheetByName(CFG.ARCHIVE),user,true):[];timing.archiveReadMs=Date.now()-mark;mark=Date.now();
  const safeReports=reports.map(clientSafeReport_);
  const safeArchived=archived.map(clientSafeReport_);
  const result={
    apiVersion:'2.20261207',
    user:{username:String(user.username),displayName:String(user.displayName||user.username),role:String(user.role||'inspector'),inspectorCode:String(user.inspectorCode||''),profilePhoto:String(user.profilePhoto||'')},
    base:base||{shifts:[],inspectors:[],operators:[],defects:[],customers:[],products:[]},
    reports:safeReports,
    archived:safeArchived,
    stats:stats_(safeReports),
     editRequests:editRequestRowsForUser_(user),
     editAudit:user.role==='admin'?editAuditRowsForUser_(user):[]
  };
  timing.serializeMs=Date.now()-mark;timing.totalMs=Date.now()-started;result._timing=timing;
  return result;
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
  const _started=Date.now(),_timing={};let _mark=Date.now();
  const user=session_(token),ss=SpreadsheetApp.getActive();_timing.sessionMs=Date.now()-_mark;_mark=Date.now();
  const sh=ss.getSheetByName(CFG.REPORTS);
  if(!sh)throw new Error('برگه مرجع ثبت پیدا نشد.');
  const schema=reportSchema_(sh),ix=schema.index;_timing.schemaMs=Date.now()-_mark;_mark=Date.now();
  if(!d||!/^[0-9]{4}\/[0-9]{2}\/[0-9]{2}$/.test(String(d.date||'')))throw new Error('تاریخ شمسی معتبر را از تقویم انتخاب کنید.');
  const requestedId=String(d.id||'').trim();let at=0,old=null;
  if(requestedId){const idCol=ix['شناسه گزارش']+1,lastRow=sh.getLastRow();if(idCol<1)throw new Error('ستون شناسه گزارش در ساختار شیت پیدا نشد.');if(lastRow>=schema.dataStart){const ids=sh.getRange(schema.dataStart,idCol,lastRow-schema.dataStart+1,1).getDisplayValues();for(let i=0;i<ids.length;i++)if(String(ids[i][0])===requestedId){at=schema.dataStart+i;old=sh.getRange(at,1,1,schema.headers.length).getValues()[0];break;}}}
  if(requestedId&&!old)throw new Error('گزارشی با این شناسه پیدا نشد؛ برای جلوگیری از ثبت تکراری، ویرایش انجام نشد.');
  if(user.role==='admin'&&!old)throw new Error('مدیر سامانه اجازه ثبت گزارش جدید ندارد؛ فقط می‌تواند سوابق موجود را مشاهده یا ویرایش کند.');
  const oldValue=name=>old?old[ix[name]]:'',id=old?String(oldValue('شناسه گزارش')):String(Utilities.getUuid());
  if(old){if(user.role!=='admin'&&String(oldValue('کاربر ثبت‌کننده'))!==String(user.username))throw new Error('فقط صاحب گزارش یا مدیر سامانه مجاز به ویرایش است.');if(oldValue('زمان حذف'))throw new Error('این گزارش در بایگانی است.');if(user.role!=='admin'){const created=oldValue('زمان ثبت'),createdMs=created instanceof Date?created.getTime():Date.parse(created),expired=!Number.isFinite(createdMs)||Date.now()-createdMs>=3600000;if(expired&&!approvedEditGrant_(user,id))throw new Error('مهلت ویرایش یک‌ساعته این گزارش به پایان رسیده است. ابتدا درخواست ویرایش را ثبت کنید و منتظر تأیید مدیر بمانید.');}}
  const code=old?String(oldValue('کد بازرس')||''):String(user.inspectorCode||'');
  if(!code)throw new Error('برای این حساب کاربری کد بازرس تعریف نشده است. از بخش مدیریت کاربران، حساب را به یک بازرس در اطلاعات پایه متصل کنید.');
  const base=readBase_(),ins=(base.inspectors||[]).find(x=>String(x.code)===code);_timing.baseReadMs=Date.now()-_mark;_mark=Date.now();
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
  const ops={};stages.forEach(stage=>{
    let list=Array.isArray(rawOps[stage])?rawOps[stage]:(rawOps[stage]?[rawOps[stage]]:[]);
    if(!list.length)list=(legacyKeys[stage]||[]).map(k=>rawOps[k]).filter(Boolean);
    ops[stage]=list.map(normalizeCode).filter(Boolean);
    const seen=new Set();
    ops[stage].forEach(c=>{
      if(!Object.prototype.hasOwnProperty.call(operatorByCode,c))
        throw new Error('کد اپراتور «'+c+'» برای بخش «'+stage+'» در اطلاعات پایه ثبت نشده است؛ ابتدا آن را ثبت کنید.');
      if(seen.has(c))
        throw new Error('کد اپراتور «'+c+'» در مرحله «'+stage+'» تکراری است. هر کد در هر مرحله فقط یک‌بار مجاز است.');
      seen.add(c);
    });
  });
  const row=new Array(schema.headers.length).fill(''),put=(name,value)=>{if(ix[name]!==undefined)row[ix[name]]=value;};
  const targetRow=at||sh.getLastRow()+1;
  put('ردیف',targetRow-schema.dataStart+1);
  put('شناسه گزارش',id);put('کاربر ثبت‌کننده',old?oldValue('کاربر ثبت‌کننده'):user.username);put('کد بازرس',code);put('نام بازرس',inspectorName);
  put('تاریخ شمسی',String(d.date));put('تاریخ میلادی ISO',jalaliToIso_(d.date));put('شیفت کاری',String(d.shift||''));put('خط بازرسی',String(d.line||''));
  put('نام مشتری',String(d.customer||''));put('نام محصول',String(d.product||''));
  Object.keys(schema.operatorColumns||{}).forEach(stage=>{
    schema.operatorColumns[stage].forEach((pair,pos)=>{
      const c=ops[stage][pos]||'';
      row[pair.code]=c;
      row[pair.name]=c?String(operatorByCode[c]||''):'';
    });
  });
  put('تعداد بازرسی‌شده',inspected);schema.defectNames.forEach(name=>put(name,Math.max(0,Number(defs[name])||0)));
  put('جمع کل عیوب',total);put('درصد عیوب',pct);put('زمان ثبت',old?oldValue('زمان ثبت'):new Date());put('آخرین ویرایش',new Date());put('زمان حذف','');put('اپراتورها (JSON)',JSON.stringify(ops));
  _timing.prepareMs=Date.now()-_mark;_mark=Date.now();
  if(targetRow>schema.dataStart&&!at){
    // قالب ردیف جدید پیش از نوشتن کپی می‌شود تا تاریخ شمسی به تاریخ میلادی تبدیل نشود.
    sh.getRange(targetRow-1,1,1,row.length).copyTo(
      sh.getRange(targetRow,1,1,row.length),
      SpreadsheetApp.CopyPasteType.PASTE_FORMAT,false
    );
  }
  if(ix['تاریخ شمسی']!==undefined)sh.getRange(targetRow,ix['تاریخ شمسی']+1).setNumberFormat('@');
  sh.getRange(targetRow,1,1,row.length).setValues([row]);
  if(old){const grant=user.role==='admin'?null:approvedEditGrant_(user,id);if(grant){grant.sheet.getRange(grant.row,7).setValue('استفاده شد');grant.sheet.getRange(grant.row,11).clearContent();}const before={},after={};schema.headers.forEach((k,j)=>{const a=old[j],b=row[j];before[k]=a instanceof Date?a.toISOString():a;after[k]=b instanceof Date?b.toISOString():b;});appendEditAudit_({reportId:id,requestId:grant?grant.id:'',username:user.username,role:user.role,type:'ویرایش گزارش',description:user.role==='admin'?'ویرایش مستقیم مدیر':'ویرایش پس از تأیید مدیر',before,after});}else appendEditAudit_({reportId:id,username:user.username,role:user.role,type:'ثبت گزارش',description:'ثبت اولیه گزارش'});
  if(!at)sh.setRowHeight(targetRow,28);
  // اگر این گزارش اپراتورهای بیشتری از ظرفیت ستون‌های فعلی داشته باشد،
  // پس از ذخیره JSON مرجع، ساختار ستون‌های نمایشی بدون حذف داده توسعه می‌یابد.
  const needsOperatorExpansion=stages.some(stage=>ops[stage].length>((schema.operatorColumns&&schema.operatorColumns[stage])||[]).length);
  if(needsOperatorExpansion)ensureReportSchemas_();
  _timing.sheetWriteMs=Date.now()-_mark;_timing.serverTotalMs=Date.now()-_started;
  return{id,total,percentage:pct*100,_timing};
}
function mapReportRowByHeaders_(sourceSchema,targetSchema,sourceRow){
  const out=new Array(targetSchema.headers.length).fill('');
  targetSchema.headers.forEach((name,i)=>{
    const sourceIndex=sourceSchema.index[name];
    if(sourceIndex!==undefined)out[i]=sourceRow[sourceIndex];
  });
  return out;
}
function deleteReport(token,id){
  const user=session_(token),ss=SpreadsheetApp.getActive();
  ensureReportSchemas_();invalidateReportSchemaCache_();
  const sh=ss.getSheetByName(CFG.REPORTS),ar=ss.getSheetByName(CFG.ARCHIVE);
  if(!sh||!ar)throw new Error('برگه مرجع ثبت یا بایگانی پیدا نشد.');
  const sourceSchema=reportSchema_(sh),archiveSchema=reportSchema_(ar);
  const ix=sourceSchema.index,archiveIdIndex=archiveSchema.index['شناسه گزارش'];
  if(ix['شناسه گزارش']===undefined||archiveIdIndex===undefined)throw new Error('ستون شناسه گزارش در ساختار شیت پیدا نشد.');
  const lock=LockService.getScriptLock();if(!lock.tryLock(10000))throw new Error('سامانه هم‌زمان در حال پردازش است؛ چند لحظه بعد دوباره تلاش کنید.');
  try{
    const v=sh.getDataRange().getValues(),arch=ar.getDataRange().getValues();let at=-1;
    for(let i=sourceSchema.dataStart-1;i<v.length;i++)if(String(v[i][ix['شناسه گزارش']])===String(id)){at=i;break;}
    if(at<0)throw new Error('گزارش پیدا نشد.');
    const r=v[at];
    if(user.role!=='admin'&&String(r[ix['کاربر ثبت‌کننده']])!==String(user.username))throw new Error('اجازه حذف این گزارش را ندارید.');
    const alreadyArchived=arch.slice(archiveSchema.dataStart-1).some(x=>String(x[archiveIdIndex]||'')===String(id));
    if(!alreadyArchived){
      const archivedRow=mapReportRowByHeaders_(sourceSchema,archiveSchema,r);
      if(archiveSchema.index['زمان حذف']!==undefined)archivedRow[archiveSchema.index['زمان حذف']]=new Date();
      ar.appendRow(archivedRow);
    }
    const snap={};sourceSchema.headers.forEach((k,j)=>{const x=r[j];snap[k]=x instanceof Date?x.toISOString():x;});
    appendEditAudit_({reportId:id,username:user.username,role:user.role,type:'انتقال به بایگانی',description:'گزارش به بایگانی منتقل شد.',before:snap});
    sh.deleteRow(at+1);return true;
  }finally{lock.releaseLock();}
}
function restoreReport(token,id){
  const user=session_(token);
  if(user.role!=='admin')throw new Error('فقط مدیر می‌تواند بازیابی کند.');
  const ss=SpreadsheetApp.getActive();ensureReportSchemas_();invalidateReportSchemaCache_();
  const ar=ss.getSheetByName(CFG.ARCHIVE),sh=ss.getSheetByName(CFG.REPORTS);
  if(!ar||!sh)throw new Error('برگه مرجع ثبت یا بایگانی پیدا نشد.');
  const archiveSchema=reportSchema_(ar),targetSchema=reportSchema_(sh);
  const archiveIdIndex=archiveSchema.index['شناسه گزارش'],liveIdIndex=targetSchema.index['شناسه گزارش'];
  if(archiveIdIndex===undefined||liveIdIndex===undefined)throw new Error('ستون شناسه گزارش در ساختار شیت پیدا نشد.');
  const lock=LockService.getScriptLock();if(!lock.tryLock(10000))throw new Error('سامانه هم‌زمان در حال پردازش است؛ دوباره تلاش کنید.');
  try{
    const archived=ar.getDataRange().getValues(),live=sh.getDataRange().getValues();let ai=-1;
    for(let i=archiveSchema.dataStart-1;i<archived.length;i++)if(String(archived[i][archiveIdIndex]||'')===String(id)){ai=i;break;}
    if(ai<0)throw new Error('گزارش بایگانی پیدا نشد یا شناسه آن در شیت بایگانی خالی است.');
    if(!live.some((row,i)=>i>=targetSchema.dataStart-1&&String(row[liveIdIndex]||'')===String(id))){
      const restoredRow=mapReportRowByHeaders_(archiveSchema,targetSchema,archived[ai]);
      if(targetSchema.index['زمان حذف']!==undefined)restoredRow[targetSchema.index['زمان حذف']]='';
      sh.appendRow(restoredRow);
      const snap={};archiveSchema.headers.forEach((k,j)=>{const x=archived[ai][j];snap[k]=x instanceof Date?x.toISOString():x;});
      appendEditAudit_({reportId:id,username:user.username,role:'admin',type:'بازیابی گزارش',description:'گزارش از بایگانی بازیابی شد.',before:snap});
    }
    ar.deleteRow(ai+1);return true;
  }finally{lock.releaseLock();}
}
function permanentlyDeleteReport(token,id){
 if(session_(token).role!=='admin')throw new Error('فقط مدیر می‌تواند حذف دائمی انجام دهد.');
 const sh=SpreadsheetApp.getActive().getSheetByName(CFG.ARCHIVE);if(!sh)throw new Error('برگه بایگانی پیدا نشد.');
 const ix=reportSchema_(sh).index,v=sh.getDataRange().getValues(),key=String(id);
 for(let i=3;i<v.length;i++)if(String(v[i][ix['شناسه گزارش']])===key){const snap={};reportSchema_(sh).headers.forEach((k,j)=>{const x=v[i][j];snap[k]=x instanceof Date?x.toISOString():x;});appendEditAudit_({reportId:id,username:session_(token).username,role:'admin',type:'حذف دائمی گزارش',description:'گزارش برای همیشه حذف شد.',before:snap});sh.deleteRow(i+1);return true;}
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

function backupBaseEditSheets_(ss){
  const stamp=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd_HHmmss')+'_'+Utilities.getUuid().slice(0,6);
  [CFG.BASE,CFG.USERS,CFG.REPORTS,CFG.ARCHIVE].forEach(name=>{
    const source=ss.getSheetByName(name);if(!source)return;
    const copy=source.copyTo(ss);
    const safe=('پشتیبان_'+name+'_'+stamp).slice(0,95);
    copy.setName(safe);
    copy.hideSheet();
  });
}
function syncBaseEditToHistory_(ss,group,oldCode,oldTitle,newCode,newTitle){
  // Always read the live sheet structure; do not use a possibly stale 120-second schema cache.
  const normalizeDigits=value=>String(value===null||value===undefined?'':value)
    .replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d))
    .replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d));
  const norm=value=>normalizeDigits(value).trim().replace(/\\s+/g,' ').toLocaleLowerCase();
  const updated={reports:0,archive:0};
  [CFG.REPORTS,CFG.ARCHIVE].forEach(sheetName=>{
    const sh=ss.getSheetByName(sheetName);
    if(!sh||sh.getLastRow()<4)return;
    const schema=reportSchemaUncached_(sh),ix=schema.index;
    const start=schema.dataStart||4,last=sh.getLastRow(),count=last-start+1;
    if(count<=0)return;
    let changedRows=new Set();
    const replaceColumn=(header,from,to)=>{
      const col=ix[header];if(col===undefined)return;
      const rg=sh.getRange(start,col+1,count,1),values=rg.getValues(),display=rg.getDisplayValues();
      let changed=false;
      for(let i=0;i<count;i++)if(norm(display[i][0])===norm(from)){
        values[i][0]=to;changed=true;changedRows.add(i);
      }
      if(changed)rg.setValues(values);
    };
    if(group==='شیفت')replaceColumn('شیفت کاری',oldTitle,newTitle);
    if(group==='بازرس'){
      replaceColumn('کد بازرس',oldCode,newCode);
      replaceColumn('نام بازرس',oldTitle,newTitle);
    }
    if(group==='اپراتور'){
      (schema.operatorColumns?Object.keys(schema.operatorColumns):[]).forEach(stage=>{
        (schema.operatorColumns[stage]||[]).forEach(pair=>{
          const codeRange=sh.getRange(start,pair.code+1,count,1);
          const nameRange=sh.getRange(start,pair.name+1,count,1);
          const codes=codeRange.getDisplayValues(),names=nameRange.getValues();
          let nameChanged=false,codeChanged=false;
          for(let i=0;i<count;i++)if(norm(codes[i][0])===norm(oldCode)){
            if(String(names[i][0]??'')!==String(newTitle)){names[i][0]=newTitle;nameChanged=true;changedRows.add(i);}
            if(norm(oldCode)!==norm(newCode)){codes[i][0]=newCode;codeChanged=true;changedRows.add(i);}
          }
          if(nameChanged)nameRange.setValues(names);
          if(codeChanged)codeRange.setValues(codes);
        });
      });
      const jsonCol=ix['اپراتورها (JSON)'];
      if(jsonCol!==undefined){
        const rg=sh.getRange(start,jsonCol+1,count,1),values=rg.getValues();let changed=false;
        for(let i=0;i<count;i++){
          const raw=String(values[i][0]||'');if(!raw)continue;
          try{
            const parsed=JSON.parse(raw);let rowChanged=false;
            Object.keys(parsed||{}).forEach(stage=>{
              const list=Array.isArray(parsed[stage])?parsed[stage]:(parsed[stage]?[parsed[stage]]:[]);
              const next=list.map(v=>{if(norm(v)===norm(oldCode)){rowChanged=true;return newCode;}return v;});
              parsed[stage]=Array.isArray(parsed[stage])?next:(next[0]||'');
            });
            if(rowChanged){values[i][0]=JSON.stringify(parsed);changed=true;changedRows.add(i);}
          }catch(e){throw new Error('به‌روزرسانی سوابق اپراتور متوقف شد؛ JSON گزارش در برگه «'+sheetName+'» و ردیف '+(start+i)+' معتبر نیست.');}
        }
        if(changed)rg.setValues(values);
      }
    }
    if(group==='عیب'){
      const col=ix[oldTitle];
      if(col!==undefined){
        const headerRow=4; // defect labels are in row 2; row 4 is not used as a header
        const targetRow=schema.dataStart===4?2:1;
        sh.getRange(targetRow,col+1).setValue(newTitle);
      }
    }
    if(group==='مشتری')replaceColumn('نام مشتری',oldTitle,newTitle);
    if(group==='محصول')replaceColumn('نام محصول',oldTitle,newTitle);
    updated[sheetName===CFG.REPORTS?'reports':'archive']=changedRows.size;
  });
  if(group==='بازرس'){
    const users=ss.getSheetByName(CFG.USERS);
    if(users&&users.getLastRow()>=2){
      const rg=users.getRange(2,1,users.getLastRow()-1,7),v=rg.getValues();let changed=false;
      for(let i=0;i<v.length;i++)if(norm(v[i][6])===norm(oldCode)){
        v[i][1]=newTitle;v[i][6]=newCode;changed=true;
      }
      if(changed)rg.setValues(v);
    }
  }
  invalidateReportSchemaCache_();
  return updated;
}
function editBaseItem(token,group,rowNumber,code,title){
  if(session_(token).role!=='admin')throw new Error('فقط مدیر مجاز است.');
  const ss=SpreadsheetApp.getActive(),sh=ss.getSheetByName(CFG.BASE);
  if(!sh)throw new Error('برگه اطلاعات پایه پیدا نشد.');
  const row=Number(rowNumber),map={شیفت:{cols:[1]},بازرس:{cols:[2,3]},اپراتور:{cols:[4,5]},عیب:{cols:[6]},مشتری:{cols:[7]},محصول:{cols:[8]}},cfg=map[group];
  if(!cfg||!Number.isInteger(row)||row<2||row>sh.getLastRow())throw new Error('ردیف اطلاعات پایه معتبر نیست.');
  title=String(title||'').trim();if(!title)throw new Error('عنوان نمی‌تواند خالی باشد.');
  const lock=LockService.getScriptLock();if(!lock.tryLock(10000))throw new Error('سامانه هم‌زمان در حال پردازش است؛ دوباره تلاش کنید.');
  try{
    const old=sh.getRange(row,cfg.cols[0],1,cfg.cols.length).getDisplayValues()[0];
    const oldCode=cfg.cols.length===2?String(old[0]||'').trim():'';
    const oldTitle=String(old[cfg.cols.length===2?1:0]||'').trim();
    if(!oldTitle)throw new Error('رکورد اطلاعات پایه خالی است.');
    code=cfg.cols.length===2?String(code||'').trim():'';
    if(cfg.cols.length===2&&!code)throw new Error('کد الزامی است.');
    const norm=v=>String(v||'').trim().replace(/\s+/g,' ').toLocaleLowerCase();
    for(let r=2;r<=sh.getLastRow();r++){
      if(r===row)continue;
      const other=sh.getRange(r,cfg.cols[0],1,cfg.cols.length).getDisplayValues()[0];
      if(cfg.cols.length===2){
        if(norm(other[0])&&norm(other[0])===norm(code))throw new Error('این کد قبلاً به شخص دیگری اختصاص داده شده است.');
      }else if(norm(other[0])&&norm(other[0])===norm(title))throw new Error('این عنوان قبلاً در اطلاعات پایه ثبت شده است.');
    }
    // Snapshot of the master data, users, live reports and archive before changing any historical value.
    backupBaseEditSheets_(ss);
    const syncResult=syncBaseEditToHistory_(ss,group,oldCode,oldTitle,code,title);
    if(cfg.cols.length===2)sh.getRange(row,cfg.cols[0],1,2).setValues([[code,title]]);
    else sh.getRange(row,cfg.cols[0]).setValue(title);
    SpreadsheetApp.flush();
    return {success:true,updatedHistory:true,backupCreated:true,synchronizedRows:syncResult};
  }finally{lock.releaseLock();}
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
function setUserProfilePhoto(token,dataUrl){const user=session_(token),value=String(dataUrl||'');if(value.indexOf('data:image/')!==0||!/;base64,[A-Za-z0-9+/=]+$/.test(value))throw new Error('قالب عکس پروفایل معتبر نیست.');if(value.length>45000)throw new Error('حجم عکس بیش از حد مجاز است؛ لطفاً عکس کوچک‌تری انتخاب کنید.');const sh=SpreadsheetApp.getActive().getSheetByName(CFG.USERS);if(!sh)throw new Error('برگه کاربران پیدا نشد.');if(sh.getLastColumn()<8)sh.getRange(1,8).setValue('عکس پروفایل');const found=findUserRowWithIndex_(sh,user.username);if(!found)throw new Error('حساب کاربری پیدا نشد.');sh.getRange(found.row,8).setNumberFormat('@').setValue(value);return{saved:true,username:user.username};}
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
  invalidateReportSchemaCache_();
  const ss=SpreadsheetApp.getActive(),base=readBase_();let reports=ss.getSheetByName(CFG.REPORTS),archive=ss.getSheetByName(CFG.ARCHIVE);
  if(!reports)reports=ss.insertSheet(CFG.REPORTS);if(!archive)archive=ss.insertSheet(CFG.ARCHIVE);
  const names=(base.defects||[]).map(x=>String(x.title||'').trim()).filter(Boolean).map(x=>x==='دفرگی'?'دفرمگی':x);
  ensureOneReportSchema_(reports,names);ensureOneReportSchema_(archive,names);
  formatAndRepairReportSheet_(reports);formatAndRepairReportSheet_(archive);
  formatReportLayout_(reports);formatReportLayout_(archive);
  repairVisiblePercentColumn_(reports);repairVisiblePercentColumn_(archive);
  invalidateReportSchemaCache_();
}

// ترمیم مستقل و قطعی ستون درصد؛ مستقل از تشخیص schema و ستون‌های مخفی
function repairVisiblePercentColumn_(sh){
  if(!sh||sh.getLastRow()<4)return;
  const schema=reportSchema_(sh),ix=schema.index,last=sh.getLastRow(),count=last-schema.dataStart+1;
  if(ix['جمع کل عیوب']===undefined||ix['درصد عیوب']===undefined)throw new Error('ستون‌های جمع کل یا درصد عیوب پیدا نشدند؛ ترمیم متوقف شد.');
  const rows=sh.getRange(schema.dataStart,1,count,schema.headers.length).getValues();
  const totals=rows.map(r=>[schema.defectNames.reduce((sum,n)=>sum+(Number(r[ix[n]])||0),0)]);
  const percentages=rows.map((r,i)=>{const inspected=Number(r[ix['تعداد بازرسی‌شده']])||0;return [inspected?totals[i][0]/inspected:0];});
  sh.getRange(schema.dataStart,ix['جمع کل عیوب']+1,count,1).setValues(totals).setNumberFormat('#,##0');
  sh.getRange(schema.dataStart,ix['درصد عیوب']+1,count,1).setValues(percentages).setNumberFormat('0.00%');
}
// ترمیم ایمن و محدود به «مرجع ثبت»؛ ابتدا اعتبارسنجی، سپس پشتیبان و در پایان بازنویسی فشرده.
function repairReportSheetsOnce(){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(30000))throw new Error('سامانه در حال ذخیره گزارش است؛ چند لحظه بعد دوباره اجرا کنید.');
  try{
    const ss=SpreadsheetApp.getActive(),sh=ss.getSheetByName(CFG.REPORTS);
    if(!sh)throw new Error('برگه مرجع ثبت پیدا نشد.');
    if(sh.getLastRow()<4)return 'برگه مرجع ثبت گزارش قابل ترمیمی ندارد.';
    invalidateReportSchemaCache_();
    const schema=reportSchema_(sh),ix=schema.index;
    if(ix['شناسه گزارش']===undefined||ix['ردیف']===undefined||ix['تاریخ شمسی']===undefined)
      throw new Error('ستون‌های شناسه گزارش، ردیف یا تاریخ شمسی شناسایی نشدند؛ هیچ تغییری انجام نشد.');
    const backupName=backupReportSheetBeforeSchemaChange_(sh);
    formatAndRepairReportSheet_(sh);
    formatReportLayout_(sh);
    invalidateReportSchemaCache_();
    return 'ترمیم فقط برگه مرجع ثبت انجام شد. گزارش‌های معتبر حفظ و فشرده‌سازی شدند؛ نسخه پشتیبان: '+backupName;
  }finally{lock.releaseLock();}
}

function formatAndRepairReportSheet_(sh){
 if(!sh||sh.getLastRow()<4)return;
 const schema=reportSchema_(sh),ix=schema.index,start=schema.dataStart,last=sh.getLastRow(),width=schema.headers.length;
 const source=sh.getRange(start,1,last-start+1,width);
 const values=source.getValues(),display=source.getDisplayValues();
 const idCol=ix['شناسه گزارش'],rowCol=ix['ردیف'],dateCol=ix['تاریخ شمسی'],isoCol=ix['تاریخ میلادی ISO'];
 if(idCol===undefined||rowCol===undefined||dateCol===undefined)throw new Error('ساختار ستون‌های اصلی معتبر نیست؛ ترمیم متوقف شد.');
 const kept=[],base=readBase_(),byCode={};
 (base.operators||[]).forEach(x=>{byCode[String(x.code||'').trim()]=String(x.title||'').trim();});
 const allowedGarbageCols=new Set([rowCol,dateCol]);
 if(isoCol!==undefined)allowedGarbageCols.add(isoCol);
 for(let i=0;i<values.length;i++){
   const r=values[i],id=String(r[idCol]===null?'':r[idCol]).trim();
   if(!id){
     const unexpected=[];
     for(let j=0;j<r.length;j++){
       const v=r[j];
       if(v!==''&&v!==null&&v!==undefined&&!allowedGarbageCols.has(j))unexpected.push(schema.headers[j]||('ستون '+(j+1)));
     }
     if(unexpected.length)throw new Error('در ردیف '+(start+i)+' اطلاعاتی بدون شناسه گزارش در ستون «'+unexpected.slice(0,4).join('، ')+'» پیدا شد. برای جلوگیری از حذف احتمالی اطلاعات، هیچ تغییری انجام نشد.');
     continue;
   }
   r[rowCol]=kept.length+1;
   if(isoCol!==undefined){
     const iso=r[isoCol],s=(iso instanceof Date)?Utilities.formatDate(iso,'GMT','yyyy-MM-dd'):String(iso||'').trim();
     const m=s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
     let valid=false;
     if(m){
       const y=Number(m[1]),mo=Number(m[2]),d=Number(m[3]),dt=new Date(Date.UTC(y,mo-1,d));
       valid=dt.getUTCFullYear()===y&&dt.getUTCMonth()+1===mo&&dt.getUTCDate()===d&&y>=1900&&y<=2200;
     }
     if(valid){
       const dt=new Date(Date.UTC(Number(m[1]),Number(m[2])-1,Number(m[3])));
       const fmt=new Intl.DateTimeFormat('en-US-u-ca-persian-nu-latn',{timeZone:'UTC',year:'numeric',month:'2-digit',day:'2-digit'});
       const p={};fmt.formatToParts(dt).forEach(x=>{if(x.type==='year'||x.type==='month'||x.type==='day')p[x.type]=x.value;});
       r[dateCol]=String(p.year)+'/'+String(p.month).padStart(2,'0')+'/'+String(p.day).padStart(2,'0');
     }else{
       const shown=String(display[i][dateCol]||'').trim();
       const existing=String(r[dateCol]||'').trim();
       const candidate=/^\d{4}[\/-]\d{1,2}[\/-]\d{1,2}$/.test(shown)?shown:existing;
       if(/^\d{4}[\/-]\d{1,2}[\/-]\d{1,2}$/.test(candidate))
         r[dateCol]=candidate.replace(/-/g,'/').replace(/^(\d{4})\/(\d)\/(\d)$/,'$1/0$2/0$3').replace(/^(\d{4})\/(\d{2})\/(\d)$/,'$1/$2/0$3');
       // اگر ISO نامعتبر باشد، تاریخ موجود دست‌نخورده می‌ماند.
     }
   }
   Object.keys(schema.operatorColumns||{}).forEach(stage=>{
     schema.operatorColumns[stage].forEach(pair=>{
       const code=String(r[pair.code]||'').trim();
       if(code&&byCode[code])r[pair.name]=byCode[code];
     });
   });
   const total=schema.defectNames.reduce((v,n)=>v+(Number(r[ix[n]])||0),0),count=Number(r[ix['تعداد بازرسی‌شده']])||0;
   if(ix['جمع کل عیوب']!==undefined)r[ix['جمع کل عیوب']]=total;
   if(ix['درصد عیوب']!==undefined)r[ix['درصد عیوب']]=count?total/count:0;
   kept.push(r);
 }
 // پاک‌کردن محتوای محدوده قبلی، سپس نوشتن پیوسته فقط گزارش‌های دارای شناسه.
 source.clearContent();
 if(kept.length)sh.getRange(start,1,kept.length,width).setValues(kept);
 const written=kept.length;
 if(written){
   sh.getRange(start,dateCol+1,written,1).setNumberFormat('@');
   ['تعداد بازرسی‌شده','جمع کل عیوب'].concat(schema.defectNames).forEach(n=>{if(ix[n]!==undefined)sh.getRange(start,ix[n]+1,written,1).setNumberFormat('#,##0');});
   if(ix['درصد عیوب']!==undefined)sh.getRange(start,ix['درصد عیوب']+1,written,1).setNumberFormat('0.00%');
 }
}
function formatReportLayout_(sh){
 if(!sh||sh.getLastColumn()<1)return;
 const schema=reportSchema_(sh),ix=schema.index,n=sh.getLastColumn(),last=Math.max(3,sh.getLastRow());
 sh.setRightToLeft(true);sh.setFrozenRows(3);sh.setRowHeight(1,38);sh.setRowHeight(2,32);sh.setRowHeight(3,30);
 sh.showColumns(1,n);
 sh.getRange(1,1,last,n).setFontFamily('Calibri').setFontSize(11).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
 const header=sh.getRange(1,1,3,n);header.setBorder(true,true,true,true,true,true,'#9fbad0',SpreadsheetApp.BorderStyle.SOLID);
 sh.getRange(1,1,1,n).setBackground('#24476b').setFontColor('#ffffff');
 sh.getRange(2,1,1,n).setBackground('#d7e8f5').setFontColor('#17324d');
 sh.getRange(3,1,1,n).setBackground('#edf3f8').setFontColor('#17324d');
 if(last>=4){sh.getRange(4,1,last-3,n).setBorder(true,true,true,true,true,true,'#d7dee7',SpreadsheetApp.BorderStyle.SOLID);sh.setRowHeights(4,last-3,28);}
 const widths={1:55,2:100,3:82,4:125,5:75,6:78,7:105,8:145,9:115};
 Object.keys(widths).forEach(k=>sh.setColumnWidth(Number(k),widths[k]));
 Object.keys(schema.operatorColumns).forEach(stage=>schema.operatorColumns[stage].forEach(pair=>{sh.setColumnWidth(pair.code+1,65);sh.setColumnWidth(pair.name+1,118);}));
 schema.defectNames.forEach(n=>{if(ix[n]!==undefined)sh.setColumnWidth(ix[n]+1,92);});
 if(ix['جمع کل عیوب']!==undefined)sh.setColumnWidth(ix['جمع کل عیوب']+1,100);
 if(ix['درصد عیوب']!==undefined)sh.setColumnWidth(ix['درصد عیوب']+1,95);
 const firstSystemCol=ix['شناسه گزارش']!==undefined?ix['شناسه گزارش']+1:0;
 if(firstSystemCol>0&&n>=firstSystemCol)sh.hideColumns(firstSystemCol,n-firstSystemCol+1);
 if(last>=4){
   ['تعداد بازرسی‌شده','جمع کل عیوب'].concat(schema.defectNames).forEach(name=>{if(ix[name]!==undefined)sh.getRange(4,ix[name]+1,last-3,1).setNumberFormat('#,##0');});
   if(ix['درصد عیوب']!==undefined)sh.getRange(4,ix['درصد عیوب']+1,last-3,1).setNumberFormat('0.00%');
   if(ix['تاریخ شمسی']!==undefined)sh.getRange(4,ix['تاریخ شمسی']+1,last-3,1).setNumberFormat('@');
 }
}
function reportStages_(){return ['کلینج اول','کلینج دوم','ناخنی','تست نشتی خشک/اتک','تست نشتی غوطه‌وری در آب'];}
function dynamicOperatorHeader_(stage,n,kind){return stage+' - اپراتور '+n+' - '+kind;}
function backupReportSheetBeforeSchemaChange_(sh){
 if(!sh||sh.getLastRow()<1||sh.getLastColumn()<1)return '';
 const ss=sh.getParent(),stamp=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd_HHmmss');
 const safe=String(sh.getName()).replace(/[\\\\/?*\\[\\]:]/g,'_').slice(0,35);
 let name='پشتیبان_'+safe+'_'+stamp,seq=1;
 while(ss.getSheetByName(name))name='پشتیبان_'+safe+'_'+stamp+'_'+(seq++);
 const copy=sh.copyTo(ss).setName(name);
 copy.hideSheet();
 return name;
}
function ensureOneReportSchema_(sh,baseNames){
 const grouped=sh.getLastRow()>=3&&sh.getRange(1,1).getDisplayValue()==='ردیف';
 const oldSchema=grouped?reportSchema_(sh):null;
 const oldWidth=Math.max(1,sh.getLastColumn());
 const oldHeaders=oldSchema?oldSchema.headers:sh.getRange(1,1,1,oldWidth).getDisplayValues()[0].map(x=>String(x||'').trim());
 const oldIndex=oldSchema?oldSchema.index:{};
 if(!oldSchema)oldHeaders.forEach((h,i)=>{if(h)oldIndex[h]=i;});
 const oldStart=oldSchema?oldSchema.dataStart:2;
 const oldRows=sh.getLastRow()>=oldStart?sh.getRange(oldStart,1,sh.getLastRow()-oldStart+1,oldWidth).getValues():[];
 // ترتیب اطلاعات پایه، ترتیب مرجع انواع عیب در برنامه است.
 // ابتدا ستون‌ها دقیقاً با همین ترتیب ساخته می‌شوند؛ انواع قدیمیِ خارج از فهرست
 // نیز در انتها حفظ می‌شوند تا داده‌های تاریخی حذف نشوند.
 const names=[];
 (baseNames||[]).forEach(n=>{
   n=String(n||'').trim();
   if(n&&n!=='تاریخ'&&!names.includes(n))names.push(n==='دفرگی'?'دفرمگی':n);
 });
 (oldSchema?oldSchema.defectNames:oldHeaders).forEach(n=>{
   n=String(n||'').trim();
   if(n&&n!=='تاریخ'&&!REPORT_MAIN_HEADERS.includes(n)&&!REPORT_SYSTEM_HEADERS.includes(n)&&!REPORT_TAIL_HEADERS.includes(n)&&!REPORT_CORE_HEADERS.includes(n)&&!/^ردیف$/.test(n)&&!/^اپراتور /.test(n)&&!names.includes(n))names.push(n==='دفرگی'?'دفرمگی':n);
 });
 const stages=reportStages_(),counts={};stages.forEach((stage,i)=>counts[stage]=[1,1,1,2,2][i]);
 const oldOpsByRow={};
 oldRows.forEach((r,rowNo)=>{
   if(oldSchema&&oldSchema.index['شناسه گزارش']!==undefined&&!r[oldSchema.index['شناسه گزارش']])return;
   let parsed={};
   if(oldSchema&&oldSchema.index['اپراتورها (JSON)']!==undefined&&r[oldSchema.index['اپراتورها (JSON)']]){
     try{parsed=JSON.parse(String(r[oldSchema.index['اپراتورها (JSON)']]))||{};}catch(e){throw new Error('JSON اپراتورهای ردیف '+(oldStart+rowNo)+' قابل خواندن نیست؛ هیچ تغییری در شیت انجام نشد.');}
   }
   const rowOps={};
   stages.forEach(stage=>{
     let list=Array.isArray(parsed[stage])?parsed[stage]:(parsed[stage]?[parsed[stage]]:[]);
     if(!list.length&&oldSchema&&oldSchema.operatorColumns&&oldSchema.operatorColumns[stage]){
       list=oldSchema.operatorColumns[stage].map(p=>r[p.code]).filter(v=>v!==''&&v!==null);
     }
     if(!list.length&&!oldSchema){
       const legacyByStage={
         'کلینج اول':['کلینج اول - کد'],
         'کلینج دوم':['کلینج دوم - کد'],
         'ناخنی':['ناخنی - کد'],
         'تست نشتی خشک/اتک':['تست نشتی خشک/اتک - اپراتور ۱ - کد','تست نشتی خشک/اتک - اپراتور ۲ - کد'],
         'تست نشتی غوطه‌وری در آب':['تست نشتی غوطه‌وری - اپراتور ۱ - کد','تست نشتی غوطه‌وری - اپراتور ۲ - کد']
       };
       list=(legacyByStage[stage]||[]).map(h=>oldIndex[h]!==undefined?r[oldIndex[h]]:'').filter(v=>v!==''&&v!==null);
     }
     rowOps[stage]=list.map(v=>String(v||'').trim()).filter(Boolean);
     counts[stage]=Math.max(counts[stage],rowOps[stage].length);
   });
   oldOpsByRow[rowNo]=rowOps;
 });
 const operatorHeaders=[],operatorPositions={};stages.forEach(stage=>{
   operatorPositions[stage]=[];
   for(let n=1;n<=counts[stage];n++){
     const code=dynamicOperatorHeader_(stage,n,'کد'),name=dynamicOperatorHeader_(stage,n,'نام');
     operatorHeaders.push(code,name);operatorPositions[stage].push({codeHeader:code,nameHeader:name});
   }
 });
 const headers=REPORT_MAIN_HEADERS.concat(names,['جمع کل عیوب','درصد عیوب'],operatorHeaders,REPORT_SYSTEM_HEADERS);
 const alreadyCanonical=oldSchema&&oldSchema.canonical&&oldSchema.headers.length===headers.length&&headers.every((h,i)=>oldSchema.headers[i]===h);
 if(alreadyCanonical)return;
 // پیش از هر بازسازی مخرب، یک کپی کامل و مخفی از شیت نگه‌داری می‌شود.
 backupReportSheetBeforeSchemaChange_(sh);
 const rows=[];
 oldRows.forEach((old,rowNo)=>{
   if(oldSchema&&oldSchema.index['شناسه گزارش']!==undefined&&!old[oldSchema.index['شناسه گزارش']])return;
   const row=new Array(headers.length).fill('');
   const get=(name)=>oldIndex[name]!==undefined?old[oldIndex[name]]:'';
   const put=(name,value)=>{const i=headers.indexOf(name);if(i>=0)row[i]=value;};
   put('ردیف',rows.length+1);
   ['تاریخ شمسی','کد بازرس','نام بازرس','شیفت کاری','خط بازرسی','نام مشتری','نام محصول','تعداد بازرسی‌شده','شناسه گزارش','کاربر ثبت‌کننده','تاریخ میلادی ISO','زمان ثبت','آخرین ویرایش','زمان حذف','اپراتورها (JSON)'].forEach(name=>put(name,get(name)));
   const oldJson=get('عیوب (JSON)');
   let defectJson={};
   if(oldJson){try{defectJson=normalizeDefects_(JSON.parse(String(oldJson)));}catch(e){throw new Error('JSON عیوب ردیف '+(oldStart+rowNo)+' قابل خواندن نیست؛ هیچ تغییری در شیت انجام نشد.');}}
   names.forEach(name=>{
     const direct=get(name);
     const value=(direct!==''&&direct!==null)?direct:(Object.prototype.hasOwnProperty.call(defectJson,name)?defectJson[name]:0);
     put(name,Number(value)||0);
   });
   const ops=oldOpsByRow[rowNo]||{};
   stages.forEach(stage=>{
     const pairs=operatorPositions[stage];
     pairs.forEach((p,i)=>{
       const code=ops[stage]&&ops[stage][i]?ops[stage][i]:'';
       put(p.codeHeader,code);
       if(code&&oldSchema&&oldSchema.index[dynamicOperatorHeader_(stage,i+1,'نام')]!==undefined)put(p.nameHeader,get(dynamicOperatorHeader_(stage,i+1,'نام')));
     });
   });
   const total=names.reduce((sum,name)=>sum+(Number(row[headers.indexOf(name)])||0),0);
   const inspected=Number(row[headers.indexOf('تعداد بازرسی‌شده')])||0;
   put('جمع کل عیوب',total);put('درصد عیوب',inspected?total/inspected:0);
   rows.push(row);
 });
 const n=headers.length,top=new Array(n).fill(''),mid=new Array(n).fill(''),low=new Array(n).fill('');
 ['ردیف','تاریخ','کد بازرس','نام بازرس','شیفت','خط بازرسی','مشتری','محصول','تعداد بازرسی‌شده'].forEach((x,i)=>top[i]=x);
 let col=9;
 const defectStart=col;
 if(names.length){top[col]='اطلاعات عیوب';names.forEach((name,i)=>{mid[col+i]=name;low[col+i]='تعداد';});col+=names.length;}
 const totalCol=col,percentCol=col+1;
 top[totalCol]='جمع کل عیوب';top[percentCol]='درصد عیوب';col+=2;
 const operatorStart=col;
 stages.forEach(stage=>{
   const start=col,count=counts[stage];
   top[start]=stage;
   for(let i=1;i<=count;i++){mid[col]='اپراتور '+i;low[col]='کد';low[col+1]='نام';col+=2;}
 });
 const systemStart=col;
 REPORT_SYSTEM_HEADERS.forEach((name,i)=>low[systemStart+i]=name);
 // تمام اعتبارسنجی‌ها و آماده‌سازی داده‌ها پیش از پاک‌سازی انجام شده‌اند.
 sh.setFrozenRows(0);
 const existing=sh.getDataRange();existing.breakApart();sh.clear();
 sh.getRange(1,1,3,n).setValues([top,mid,low]);
 for(let k=1;k<=9;k++)sh.getRange(1,k,3,1).merge();
 if(names.length)sh.getRange(1,defectStart+1,1,names.length).merge();
 sh.getRange(1,totalCol+1,3,1).merge();sh.getRange(1,percentCol+1,3,1).merge();
 col=operatorStart+1;
 stages.forEach(stage=>{
   const count=counts[stage],span=count*2;
   sh.getRange(1,col,1,span).merge();
   for(let i=0;i<count;i++)sh.getRange(2,col+i*2,1,2).merge();
   col+=span;
 });
 if(n>systemStart)sh.hideColumns(systemStart+1,n-systemStart);
 sh.setFrozenRows(3);sh.setRightToLeft(true);sh.setRowHeights(1,3,30);
 if(rows.length)sh.getRange(4,1,rows.length,n).setValues(rows);
}
function reportSchema_(sh){
 if(!sh)throw new Error('برگه گزارش پیدا نشد.');
 const cache=CacheService.getScriptCache(),cacheKey='sir_report_schema_'+sh.getSheetId(),cached=cache.get(cacheKey);
 if(cached){try{return JSON.parse(cached);}catch(e){cache.remove(cacheKey);}}
 const schema=reportSchemaUncached_(sh);
 try{cache.put(cacheKey,JSON.stringify(schema),120);}catch(e){}
 return schema;
}
function invalidateReportSchemaCache_(){
 const cache=CacheService.getScriptCache(),ss=SpreadsheetApp.getActive();
 [CFG.REPORTS,CFG.ARCHIVE].forEach(name=>{const sh=ss&&ss.getSheetByName(name);if(sh)cache.remove('sir_report_schema_'+sh.getSheetId());});
}
function reportSchemaUncached_(sh){
 const grouped=sh.getLastRow()>=3&&sh.getRange(1,1).getDisplayValue()==='ردیف';
 if(!grouped){
   const headers=sh.getRange(1,1,1,Math.max(1,sh.getLastColumn())).getDisplayValues()[0].map(x=>String(x||'').trim()),index={};
   headers.forEach((n,i)=>{if(n)index[n]=i;});
   const defectNames=headers.filter(n=>n&&!REPORT_CORE_HEADERS.includes(n)&&!REPORT_TAIL_HEADERS.includes(n)&&!REPORT_SYSTEM_HEADERS.includes(n));
   return{headers,index,defectNames,dataStart:2,operatorColumns:{}};
 }
 const width=Math.max(1,sh.getLastColumn()),row1=sh.getRange(1,1,1,width).getDisplayValues()[0].map(x=>String(x||'').trim());
 const row2=sh.getRange(2,1,1,width).getDisplayValues()[0].map(x=>String(x||'').trim());
 const row3=sh.getRange(3,1,1,width).getDisplayValues()[0].map(x=>String(x||'').trim());
 const merged=sh.getRange(1,1,1,width).getMergedRanges();
 const defectRange=merged.find(r=>String(r.getCell(1,1).getDisplayValue()).trim()==='اطلاعات عیوب');
 const defectStart=defectRange?defectRange.getColumn():0;
 const totalCol=row1.indexOf('جمع کل عیوب')+1,percentCol=row1.indexOf('درصد عیوب')+1;
 const operatorColumns={},headers=new Array(width).fill('');let canonical=true;
 REPORT_MAIN_HEADERS.forEach((h,i)=>{headers[i]=h;});
 const index={};
 REPORT_MAIN_HEADERS.forEach((h,i)=>{index[h]=i;});
 reportStages_().forEach(stage=>{
   const group=merged.find(r=>String(r.getCell(1,1).getDisplayValue()).trim()===stage);
   if(!group)return;
   const start=group.getColumn(),pairs=[],count=Math.floor(group.getNumColumns()/2);
   for(let n=1;n<=count;n++){
     const code=start-1+(n-1)*2,name=code+1;
     if(row2[code]!=='اپراتور '+n||row3[code]!=='کد'||row3[name]!=='نام')canonical=false;
     const codeHeader=dynamicOperatorHeader_(stage,n,'کد'),nameHeader=dynamicOperatorHeader_(stage,n,'نام');
     headers[code]=codeHeader;headers[name]=nameHeader;index[codeHeader]=code;index[nameHeader]=name;
     if(n===1){
       if(stage==='تست نشتی خشک/اتک'){index['تست نشتی خشک/اتک - اپراتور ۱ - کد']=code;index['تست نشتی خشک/اتک - اپراتور ۱ - نام']=name;}
       else if(stage==='تست نشتی غوطه‌وری در آب'){index['تست نشتی غوطه‌وری - اپراتور ۱ - کد']=code;index['تست نشتی غوطه‌وری - اپراتور ۱ - نام']=name;}
       else{index[stage+' - کد']=code;index[stage+' - نام']=name;}
     }
     if(n===2&&(stage==='تست نشتی خشک/اتک'||stage==='تست نشتی غوطه‌وری در آب')){
       const legacy=stage==='تست نشتی غوطه‌وری در آب'?'تست نشتی غوطه‌وری':'تست نشتی خشک/اتک';
       index[legacy+' - اپراتور ۲ - کد']=code;index[legacy+' - اپراتور ۲ - نام']=name;
     }
     pairs.push({code,name});
   }
   operatorColumns[stage]=pairs;
 });
 const defectNames=[];
 if(defectStart&&totalCol>defectStart){
   for(let c=defectStart-1;c<totalCol-1;c++){
     const name=row2[c]||row1[c]||'';
     if(name&&name!=='تاریخ'&&!REPORT_MAIN_HEADERS.includes(name)&&!REPORT_TAIL_HEADERS.includes(name)&&!REPORT_SYSTEM_HEADERS.includes(name)&&!/^اپراتور /.test(name)){defectNames.push(name);headers[c]=name;index[name]=c;}
   }
 }
 if(!defectRange||defectStart!==10||!totalCol||!percentCol||totalCol!==defectStart+defectNames.length||percentCol!==totalCol+1)canonical=false;
 if(totalCol){headers[totalCol-1]='جمع کل عیوب';index['جمع کل عیوب']=totalCol-1;}
 if(percentCol){headers[percentCol-1]='درصد عیوب';index['درصد عیوب']=percentCol-1;}
 const allHeaderMerges=sh.getRange(1,1,3,width).getMergedRanges();
 const hasMerge=(row,col,rowSpan,colSpan)=>allHeaderMerges.some(r=>r.getRow()===row&&r.getColumn()===col&&r.getNumRows()===rowSpan&&r.getNumColumns()===colSpan);
 for(let c=1;c<=9;c++)if(!hasMerge(1,c,3,1))canonical=false;
 if(defectRange&&!hasMerge(1,defectStart,1,defectNames.length))canonical=false;
 if(totalCol&&!hasMerge(1,totalCol,3,1))canonical=false;
 if(percentCol&&!hasMerge(1,percentCol,3,1))canonical=false;
 reportStages_().forEach(stage=>{
   const pairs=operatorColumns[stage]||[];
   if(!pairs.length)canonical=false;
   if(pairs.length){
     const first=pairs[0].code+1,last=pairs[pairs.length-1].name+1;
     const group=merged.find(r=>r.getColumn()===first&&r.getNumColumns()===last-first+1);
     if(!group)canonical=false;
     pairs.forEach((p,n)=>{if(!hasMerge(2,p.code+1,1,2))canonical=false;});
   }
 });
 for(let c=0;c<width;c++){const h=row3[c];if(REPORT_SYSTEM_HEADERS.includes(h)){headers[c]=h;index[h]=c;}}
 const aliases={'تاریخ شمسی':1,'کد بازرس':2,'نام بازرس':3,'شیفت کاری':4,'خط بازرسی':5,'نام مشتری':6,'نام محصول':7,'تعداد بازرسی‌شده':8};
 Object.keys(aliases).forEach(k=>index[k]=k==='تاریخ شمسی'?1:aliases[k]);
 return{headers,index,defectNames,dataStart:4,operatorColumns,defectStart,totalCol:totalCol||0,percentCol:percentCol||0,canonical};
}


/**
 * ابزار کنترل و اصلاح تاریخ‌های برگه «مرجع ثبت».
 * منبع بازیابی، ستون «تاریخ میلادی ISO» است که هنگام ثبت گزارش
 * مستقیماً از تاریخ انتخاب‌شده در برنامه ساخته می‌شود.
 * این توابع فقط از ویرایشگر Apps Script اجرا می‌شوند و در API عمومی نیستند.
 */
function normalizeIsoDateCell_(value, spreadsheetTimeZone){
  if(value instanceof Date && !isNaN(value.getTime())){
    return Utilities.formatDate(value, spreadsheetTimeZone || Session.getScriptTimeZone() || 'GMT', 'yyyy-MM-dd');
  }
  const s=String(value===null||value===undefined?'':value).trim()
    .replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d))
    .replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d));
  const m=s.match(/^(\d{4}-\d{2}-\d{2})(?:[T ].*)?$/);
  if(!m)return '';
  const p=m[1].split('-').map(Number),d=new Date(Date.UTC(p[0],p[1]-1,p[2]));
  if(d.getUTCFullYear()!==p[0]||d.getUTCMonth()+1!==p[1]||d.getUTCDate()!==p[2])return '';
  return m[1];
}
function normalizeJalaliDateCell_(value, spreadsheetTimeZone){
  if(value instanceof Date && !isNaN(value.getTime())){
    return Utilities.formatDate(value,spreadsheetTimeZone || Session.getScriptTimeZone() || 'GMT','yyyy/MM/dd');
  }
  const s=String(value===null||value===undefined?'':value).trim()
    .replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d))
    .replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d))
    .replace(/[.-]/g,'/');
  const m=s.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);
  return m?m[1]+'/'+String(m[2]).padStart(2,'0')+'/'+String(m[3]).padStart(2,'0'):'';
}
function collectReportDateMismatches_(){
  const ss=SpreadsheetApp.getActive(),sh=ss&&ss.getSheetByName(CFG.REPORTS);
  if(!sh)throw new Error('برگه مرجع ثبت پیدا نشد.');
  const schema=reportSchema_(sh),ix=schema.index;
  if(ix['شناسه گزارش']===undefined||ix['تاریخ شمسی']===undefined||ix['تاریخ میلادی ISO']===undefined)
    throw new Error('ستون‌های شناسه گزارش، تاریخ شمسی یا تاریخ میلادی ISO در مرجع ثبت کامل نیستند؛ هیچ تغییری انجام نشد.');
  const last=sh.getLastRow(),start=schema.dataStart;
  if(last<start)return{ss,sh,schema,start,last,changes:[],missingIso:0,invalidIso:0};
  const width=Math.max(sh.getLastColumn(),schema.headers.length);
  const values=sh.getRange(start,1,last-start+1,width).getValues();
  const tz=ss.getSpreadsheetTimeZone(),changes=[];let missingIso=0,invalidIso=0;
  values.forEach((row,i)=>{
    const id=String(row[ix['شناسه گزارش']]||'').trim();
    if(!id)return;
    const iso=normalizeIsoDateCell_(row[ix['تاریخ میلادی ISO']],tz);
    if(!iso){if(String(row[ix['تاریخ میلادی ISO']]||'').trim())invalidIso++;else missingIso++;return;}
    let target='';
    try{target=isoToJalaliString_(iso,'');}catch(e){target='';}
    if(!target){invalidIso++;return;}
    const current=normalizeJalaliDateCell_(row[ix['تاریخ شمسی']],tz);
    if(current!==target){
      changes.push({row:start+i,id,current:current||String(row[ix['تاریخ شمسی']]||''),target,iso});
    }
  });
  return{ss,sh,schema,start,last,changes,missingIso,invalidIso};
}
/** فقط گزارش اختلاف؛ هیچ سلولی را تغییر نمی‌دهد. */
function previewReportDateRepair(){
  const a=collectReportDateMismatches_();
  const result={sheet:CFG.REPORTS,checkedRows:Math.max(0,a.last-a.start+1),mismatches:a.changes.length,missingIso:a.missingIso,invalidIso:a.invalidIso,examples:a.changes.slice(0,30)};
  Logger.log(JSON.stringify(result,null,2));
  return result;
}
/**
 * اصلاح کنترل‌شده تاریخ‌های شمسی با اتکا به ISO:
 * ابتدا نسخه کامل پشتیبان می‌سازد، سپس فقط سلول‌های تاریخِ دارای ISO معتبر و مغایر را اصلاح می‌کند.
 * ردیف‌های بدون ISO یا دارای ISO نامعتبر دست‌نخورده می‌مانند.
 */
function repairReportDatesFromISO(){
  const a=collectReportDateMismatches_();
  if(!a.changes.length){
    const noChange={message:'هیچ اختلاف قابل اصلاحی پیدا نشد؛ شیت تغییری نکرد.',mismatches:0,missingIso:a.missingIso,invalidIso:a.invalidIso};
    Logger.log(JSON.stringify(noChange,null,2));return noChange;
  }
  const stamp=Utilities.formatDate(new Date(),a.ss.getSpreadsheetTimeZone()||'GMT','yyyyMMdd_HHmmss');
  const backupName=('پشتیبان_تاریخ_'+stamp).slice(0,99);
  const backup=a.sh.copyTo(a.ss);
  backup.setName(backupName);
  const dateCol=a.schema.index['تاریخ شمسی']+1;
  a.sh.getRange(a.start,dateCol,a.last-a.start+1,1).setNumberFormat('@');
  a.changes.forEach(x=>a.sh.getRange(x.row,dateCol).setValue(x.target));
  SpreadsheetApp.flush();
  const result={message:'اصلاح تاریخ‌ها انجام شد.',backupSheet:backupName,corrected:a.changes.length,unchangedWithoutIso:a.missingIso,skippedInvalidIso:a.invalidIso,examples:a.changes.slice(0,30)};
  Logger.log(JSON.stringify(result,null,2));
  return result;
}

function readReports_(sh,user,archived){
 if(!sh)return[];const schema=reportSchema_(sh),start=Math.max(1,Number(schema.dataStart)||4);if(sh.getLastRow()<start)return[];const ix=schema.index,values=sh.getDataRange().getValues(),out=[];
 for(let i=schema.dataStart-1;i<values.length;i++){const r=values[i];if(!r[ix['شناسه گزارش']])continue;if(!archived&&r[ix['زمان حذف']])continue;
 const defects={};schema.defectNames.forEach(n=>defects[n]=Math.max(0,Number(r[ix[n]])||0));const inspectedCount=Number(r[ix['تعداد بازرسی‌شده']])||0,total=Object.values(defects).reduce((a,b)=>a+(Number(b)||0),0),percentage=inspectedCount?total/inspectedCount*100:0;
 const legacy={'کلینج اول':[r[ix['کلینج اول - کد']]],'کلینج دوم':[r[ix['کلینج دوم - کد']]],'ناخنی':[r[ix['ناخنی - کد']]],'تست نشتی خشک/اتک':[r[ix['تست نشتی خشک/اتک - اپراتور ۱ - کد']],r[ix['تست نشتی خشک/اتک - اپراتور ۲ - کد']]],'تست نشتی غوطه‌وری در آب':[r[ix['تست نشتی غوطه‌وری - اپراتور ۱ - کد']],r[ix['تست نشتی غوطه‌وری - اپراتور ۲ - کد']] ]};let operators={...legacy};const raw=String(r[ix['اپراتورها (JSON)']]||'');if(raw){let parsed;try{parsed=JSON.parse(raw);}catch(e){throw new Error('اطلاعات اپراتورهای گزارش با شناسه «'+r[ix['شناسه گزارش']]+'» قابل خواندن نیست؛ برای جلوگیری از نمایش ناقص، گزارش بارگذاری نشد.');}if(parsed&&typeof parsed==='object'&&!Array.isArray(parsed)){Object.keys(legacy).forEach(stage=>{const value=parsed[stage];if(Array.isArray(value))operators[stage]=value;else if(value!==undefined&&value!==null&&value!=='')operators[stage]=[String(value)];});}}Object.keys(operators).forEach(k=>{operators[k]=(Array.isArray(operators[k])?operators[k]:[operators[k]]).map(v=>String(v||'').trim()).filter(Boolean);});
 out.push({id:r[ix['شناسه گزارش']],owner:r[ix['کاربر ثبت‌کننده']],inspectorCode:r[ix['کد بازرس']],inspectorName:r[ix['نام بازرس']],date:r[ix['تاریخ شمسی']],dateISO:r[ix['تاریخ میلادی ISO']],shift:r[ix['شیفت کاری']],line:r[ix['خط بازرسی']],customer:r[ix['نام مشتری']],product:r[ix['نام محصول']],operators,inspectedCount,defects,total,percentage,createdAt:(r[ix['زمان ثبت']] instanceof Date?r[ix['زمان ثبت']].getTime():Date.parse(r[ix['زمان ثبت']])),deletedAt:r[ix['زمان حذف']]});
 }return out;
}
function stats_(rows){return{count:rows.length,inspected:rows.reduce((a,r)=>a+(Number(r.inspectedCount)||0),0),defects:rows.reduce((a,r)=>a+(Number(r.total)||0),0)};}
// نشست‌ها فقط در CacheService نگهداری می‌شوند تا Properties سهمیه دائمی مصرف نکند.
function clearLegacySessionProperties_(){
  const props=PropertiesService.getScriptProperties();
  const all=props.getProperties();
  Object.keys(all).forEach(key=>{
    if(key.indexOf('sess_')===0) props.deleteProperty(key);
  });
}
function saveSession_(token,user){
  const record={user:user,expiresAt:Date.now()+CFG.SESSION_SECONDS*1000};
  CacheService.getScriptCache().put('sess_'+token,JSON.stringify(record),CFG.SESSION_SECONDS);
}
function session_(token){
  if(!token||typeof token!=='string')throw new Error('نشست ورود ارسال نشده است؛ لطفاً دوباره وارد شوید.');
  const cache=CacheService.getScriptCache(),key='sess_'+token;
  let raw=cache.get(key),record=null,fromLegacy=false;
  if(!raw){
    // پشتیبانی موقت از نشست‌های قدیمی و انتقال آن‌ها به Cache.
    const props=PropertiesService.getScriptProperties();
    raw=props.getProperty(key);
    if(raw){fromLegacy=true;props.deleteProperty(key);}
  }
  if(raw){
    try{record=JSON.parse(raw);}catch(e){
      if(fromLegacy)PropertiesService.getScriptProperties().deleteProperty(key);
      throw new Error('اطلاعات نشست خراب است؛ لطفاً دوباره وارد شوید.');
    }
  }
  if(!record||!record.user||!record.user.username||Number(record.expiresAt)<=Date.now()){
    if(fromLegacy)PropertiesService.getScriptProperties().deleteProperty(key);
    cache.remove(key);
    throw new Error('نشست منقضی شده است؛ دوباره وارد شوید.');
  }
  if(fromLegacy)cache.put(key,JSON.stringify(record),Math.max(1,Math.ceil((Number(record.expiresAt)-Date.now())/1000)));
  const users=SpreadsheetApp.getActive().getSheetByName(CFG.USERS);
  if(!users)throw new Error('برگه کاربران پیدا نشد.');
  let current=null,rowNumber=Number(record.userRow||record.user.userRow||0);
  if(rowNumber>=2){
    try{
      const candidate=users.getRange(rowNumber,1,1,Math.max(8,users.getLastColumn())).getValues()[0];
      if(String(candidate[0]||'').trim()===String(record.user.username).trim())current=candidate;
    }catch(e){}
  }
  if(!current){
    const found=findUserRowWithIndex_(users,record.user.username);
    if(found){current=found.values;record.userRow=found.row;cache.put(key,JSON.stringify(record),Math.max(1,Math.ceil((Number(record.expiresAt)-Date.now())/1000)));}
  }
  if(!current||!isUserActive_(current[5])){
    cache.remove(key);
    throw new Error('دسترسی این حساب غیرفعال شده است؛ دوباره با مدیر سامانه تماس بگیرید.');
  }
  const user=record.user;
  user.userRow=Number(record.userRow||rowNumber||0);
  user.role=normalizeRole_(current[2]);
  user.displayName=String(current[1]||user.username);
  user.inspectorCode=String(current[6]||'');
  user.profilePhoto=String(current[7]||'');
  return user;
}
function hash_(p,s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s)+'|'+String(p),Utilities.Charset.UTF_8).map(b=>(b+256).toString(16).slice(-2)).join('');}
function jalaliToIso_(s){const v=String(s||'').replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d)).replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d)).trim();const m=v.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);if(!m)throw new Error('تاریخ شمسی را از تقویم انتخاب کنید.');const jy=Number(m[1]),jm=Number(m[2]),jd=Number(m[3]);if(jy<1200||jy>1600||jm<1||jm>12||jd<1||jd>31)throw new Error('تاریخ شمسی نامعتبر است.');const g=jalaliToGregorian_(jy,jm,jd);return Utilities.formatDate(new Date(Date.UTC(g.gy,g.gm-1,g.gd)),'GMT','yyyy-MM-dd');}
function jalaliToGregorian_(jy,jm,jd){const fmt=new Intl.DateTimeFormat('en-US-u-ca-persian-nu-latn',{timeZone:'UTC',year:'numeric',month:'numeric',day:'numeric'});const start=Date.UTC(jy+621,2,19),end=Date.UTC(jy+622,3,2);for(let t=start;t<=end;t+=86400000){const d=new Date(t),parts={};fmt.formatToParts(d).forEach(p=>{if(p.type==='year'||p.type==='month'||p.type==='day')parts[p.type]=Number(p.value);});if(parts.year===jy&&parts.month===jm&&parts.day===jd)return{gy:d.getUTCFullYear(),gm:d.getUTCMonth()+1,gd:d.getUTCDate()};}throw new Error('این روز در تقویم شمسی وجود ندارد.');}

function runSetupProject(){return setupProject_();}


/**
 * گزارش تشخیصی فقط‌خواندنی برای بررسی خالی‌بودن صفحه بایگانی.
 * از ویرایشگر Apps Script اجرا شود؛ هیچ داده‌ای را تغییر نمی‌دهد.
 */
function diagnoseArchiveRead_20261224(){
  const ss=SpreadsheetApp.getActive();
  const sh=ss&&ss.getSheetByName(CFG.ARCHIVE);
  if(!sh)throw new Error('برگه «بایگانی» پیدا نشد.');
  const schema=reportSchema_(sh),ix=schema.index||{},idIndex=ix['شناسه گزارش'];
  const start=Math.max(1,Number(schema.dataStart)||4);
  const lastRow=sh.getLastRow(),lastColumn=sh.getLastColumn();
  const preview=[];
  let idCount=0;
  if(lastRow>=start&&idIndex!==undefined){
    const values=sh.getRange(start,1,lastRow-start+1,lastColumn).getDisplayValues();
    values.forEach((row,i)=>{
      const id=String(row[idIndex]||'').trim();
      if(id){idCount++;if(preview.length<8)preview.push({row:start+i,id});}
    });
  }
  let readCount=null,readError='';
  try{readCount=readReports_(sh,{role:'admin',username:'diagnostic'},true).length;}
  catch(e){readError=String(e&&e.message?e.message:e);}
  const row4=lastRow>=4?sh.getRange(4,1,1,lastColumn).getDisplayValues()[0]:[];
  const nonEmptyRow4=[];
  row4.forEach((value,i)=>{if(String(value||'').trim())nonEmptyRow4.push({column:i+1,value:String(value).slice(0,250)});});
  const headerRows=sh.getRange(1,1,Math.min(3,Math.max(1,lastRow)),lastColumn).getDisplayValues();
  const result={
    sheet:CFG.ARCHIVE,lastRow,lastColumn,dataStart:schema.dataStart,
    idColumnNumber:idIndex===undefined?null:idIndex+1,
    rowsWithReportId:idCount,readReportsCount:readCount,readError,
    row4NonEmptyCells:nonEmptyRow4,headerRows
  };
  Logger.log(JSON.stringify(result,null,2));
  return result;
}
