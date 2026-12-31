/**
 * Read-only preflight for the modular rollout.
 * This function inspects the bound spreadsheet and NEVER creates, renames,
 * clears, formats, or edits any sheet or row.
 *
 * Run manually from Apps Script only after this file has been added to the
 * bound project. Review the returned JSON before any migration is approved.
 */
function moduleMigrationPreflight() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('فایل Google Sheets متصل به پروژه پیدا نشد.');

  const expectedBaseHeaders = [
    'شیفت کاری', 'کد بازرس', 'نام بازرس', 'کد اپراتور',
    'نام اپراتور', 'نوع عیب', 'مشتری', 'محصول'
  ];
  const expectedUserHeaders = [
    'نام کاربری', 'نام نمایشی', 'نقش', 'نمک رمز',
    'هش رمز', 'فعال', 'کد بازرس', 'عکس پروفایل'
  ];
  const requiredNames = [CFG.USERS, CFG.BASE, CFG.REPORTS, CFG.ARCHIVE];
  const checks = [];
  const addCheck = (id, ok, detail) => checks.push({ id: id, ok: Boolean(ok), detail: String(detail || '') });

  const sheetByName = name => ss.getSheetByName(name);
  const missing = requiredNames.filter(name => !sheetByName(name));
  addCheck('required-sheets', missing.length === 0,
    missing.length ? 'شیت‌های ضروری پیدا نشدند: ' + missing.join('، ') : 'همه شیت‌های ضروری موجود هستند.');

  const base = sheetByName(CFG.BASE);
  let baseHeaders = [];
  if (base && base.getLastRow() >= 1 && base.getLastColumn() >= 8) {
    baseHeaders = base.getRange(1, 1, 1, 8).getDisplayValues()[0].map(String);
  }
  const baseHeadersMatch = JSON.stringify(baseHeaders) === JSON.stringify(expectedBaseHeaders);
  addCheck('legacy-base-headers', baseHeadersMatch,
    baseHeadersMatch ? 'هشت ستون فعلی اطلاعات پایه دقیقاً حفظ شده‌اند.' : 'سرستون‌های هشت‌گانه اطلاعات پایه با الگوی فعلی یکسان نیستند؛ مهاجرت متوقف بماند.');

  const extensionExpected = ['شناسه ماژول', 'گروه اطلاعات', 'کد', 'عنوان', 'ترتیب', 'فعال'];
  let extensionHeaders = [];
  if (base && base.getLastColumn() >= 9) {
    extensionHeaders = base.getRange(1, 9, 1, 6).getDisplayValues()[0].map(String);
  }
  const extensionBlank = extensionHeaders.every(value => !value.trim());
  const extensionMatches = JSON.stringify(extensionHeaders) === JSON.stringify(extensionExpected);
  let extensionDataPresent = false;
  if (base && base.getLastRow() >= 2 && extensionBlank) {
    const values = base.getRange(2, 9, base.getLastRow() - 1, 6).getValues();
    extensionDataPresent = values.some(row => row.some(value => value !== '' && value !== null));
  }
  addCheck('base-extension-columns', extensionBlank ? !extensionDataPresent : extensionMatches,
    extensionBlank && !extensionDataPresent
      ? 'ستون‌های افزوده هنوز استفاده نشده‌اند و برای طرح جدید خالی هستند.'
      : extensionMatches
        ? 'سرستون‌های افزوده اطلاعات پایه با طرح ماژول سازگار هستند.'
        : 'ستون‌های I تا N دارای داده یا سرستون متفاوت هستند؛ هیچ مهاجرتی بدون بررسی دستی مجاز نیست.');

  let wasteHeaderAudit = { ok: false, headers: [], errors: [] };
  try {
    const moduleBases = ['waste-aluminum', 'waste-tanks'].map(moduleId => {
      const base = readModuleBaseData_(moduleId);
      return { moduleId, headers: wasteBuildHeaders_(base.causes || []), stations: (base.stations || []).length, machines: (base.machines || []).length, parts: (base.parts || []).length, customers: (base.customers || []).length, products: (base.products || []).length };
    });
    wasteHeaderAudit.modules = moduleBases;
    wasteHeaderAudit.ok = moduleBases.length === 2;
  } catch (error) {
    wasteHeaderAudit.errors.push(String(error && error.message || error));
  }
  addCheck('waste-cause-header-safety', wasteHeaderAudit.ok,
    wasteHeaderAudit.ok
      ? 'علت‌های ضایعات هر ماژول جداگانه با ستون‌های ثابت بررسی شدند و تداخل یا تکرار ندارند.'
      : 'ساختار علت‌های ضایعات برای ایجاد شیت امن نیست: ' + wasteHeaderAudit.errors.join(' | '));


  const users = sheetByName(CFG.USERS);
  let userHeaders = [];
  if (users && users.getLastRow() >= 1 && users.getLastColumn() >= 8) {
    userHeaders = users.getRange(1, 1, 1, 8).getDisplayValues()[0].map(String);
  }
  const userHeadersMatch = JSON.stringify(userHeaders) === JSON.stringify(expectedUserHeaders);
  addCheck('legacy-user-headers', userHeadersMatch,
    userHeadersMatch ? 'ساختار هشت‌ستونی کاربران حفظ شده است.' : 'ساختار شیت کاربران نیازمند بررسی دستی است.');

  // A username collision can make session lookup ambiguous and would create duplicate grants.
  const usernameValues = users && users.getLastRow() >= 2
    ? users.getRange(2, 1, users.getLastRow() - 1, 1).getDisplayValues()
    : [];
  const seenUsernames = new Set();
  const duplicateUsernames = [];
  usernameValues.forEach((row, index) => {
    const username = String(row[0] || '').trim();
    if (!username) return;
    const key = username.toLocaleLowerCase();
    if (seenUsernames.has(key)) duplicateUsernames.push({ row: index + 2, username });
    else seenUsernames.add(key);
  });
  addCheck('unique-usernames', duplicateUsernames.length === 0,
    duplicateUsernames.length
      ? 'نام کاربری تکراری یا غیرقابل‌تمایز در ردیف‌های کاربران وجود دارد: ' +
        duplicateUsernames.map(item => item.row + ' (' + item.username + ')').join('، ')
      : 'نام‌های کاربری خالی از تعارض هستند.');

  // Existing permission rows are authoritative. Audit them without changing them;
  // a valid populated sheet means migration has already happened, not that it failed.
  const permissionSheetName = MODULE_CONFIG_.PERMISSION_SHEET;
  const permissionSheet = sheetByName(permissionSheetName);
  const permissionAudit = moduleInspectPermissionRows_(permissionSheet, users);
  let permissionSheetDetail = '';
  if (permissionAudit.state === 'missing') {
    permissionSheetDetail = 'شیت مجوزها هنوز وجود ندارد؛ برای مهاجرت اولیه آماده است.';
  } else if (permissionAudit.state === 'empty') {
    permissionSheetDetail = 'شیت مجوزها خالی است؛ سرستون‌ها در زمان مهاجرت اولیه ایجاد می‌شوند.';
  } else if (permissionAudit.state === 'header-only') {
    permissionSheetDetail = 'سرستون‌ها معتبرند و هنوز ردیف مجوزی ثبت نشده است؛ مهاجرت اولیه آماده است.';
  } else if (permissionAudit.state === 'existing-valid') {
    permissionSheetDetail = 'ردیف‌های مجوز موجود معتبرند؛ مهاجرت قبلاً انجام شده و اطلاعات باید بدون بازنویسی حفظ شوند.';
  } else {
    permissionSheetDetail = 'ساختار یا محتوای شیت مجوزها نیازمند بررسی است: ' + permissionAudit.errors.join(' | ');
  }
  addCheck('module-permission-sheet', permissionAudit.ok, permissionSheetDetail);

  const existingCore = [CFG.REPORTS, CFG.ARCHIVE].map(name => {
    const sh = sheetByName(name);
    return {
      name,
      exists: Boolean(sh),
      lastRow: sh ? sh.getLastRow() : 0,
      lastColumn: sh ? sh.getLastColumn() : 0
    };
  });
  addCheck('inspection-report-sheets', existingCore.every(x => x.exists),
    'وضعیت شیت‌های فعلی گزارش بازرسان ثبت شد؛ هیچ داده‌ای خوانده یا تغییر داده نشد.');

  const planned = [
    { moduleId: 'waste-aluminum', report: 'گزارش ضایعات آلومینیوم', archive: 'بایگانی ضایعات آلومینیوم' },
    { moduleId: 'waste-tanks', report: 'گزارش ضایعات مخازن', archive: 'بایگانی ضایعات مخازن' }
  ].map(item => {
    const report = sheetByName(item.report);
    const archive = sheetByName(item.archive);
    let storageState = 'not-created';
    let schemaValid = null;
    let schemaError = '';
    let reportHeaders = [];
    let archiveHeaders = [];
    if (!!report !== !!archive) {
      storageState = 'partial-pair';
      schemaValid = false;
      schemaError = 'فقط یکی از دو شیت گزارش و بایگانی وجود دارد.';
    } else if (report && archive) {
      storageState = 'initialized';
      try {
        const pair = validateWasteSheetPair_(report, archive, moduleRegistry_().find(x => x.id === item.moduleId));
        schemaValid = true;
        reportHeaders = pair.reportSchema.headers;
        archiveHeaders = pair.archiveSchema.headers;
      } catch (error) {
        schemaValid = false;
        schemaError = String(error && error.message || error);
      }
    }
    return {
      moduleId: item.moduleId,
      report: { name: item.report, exists: Boolean(report), lastRow: report ? report.getLastRow() : 0 },
      archive: { name: item.archive, exists: Boolean(archive), lastRow: archive ? archive.getLastRow() : 0 },
      safeToCreateAfterApproval: !report && !archive,
      storageState,
      schemaValid,
      schemaError,
      reportHeaders,
      archiveHeaders
    };
  });
  const plannedPairsSafe = planned.every(item =>
    item.storageState === 'not-created' || item.schemaValid === true
  );
  addCheck('planned-sheet-name-collisions', plannedPairsSafe,
    plannedPairsSafe
      ? 'هر ماژول یا هنوز ایجاد نشده یا جفت شیت گزارش و بایگانی آن از نظر ساختار معتبر است.'
      : 'حداقل یک جفت شیت ناقص یا دارای ساختار نامعتبر است؛ هیچ اصلاح خودکاری انجام نشد.');
  const blocking = checks.filter(x => !x.ok);
  return {
    readOnly: true,
    spreadsheetName: ss.getName(),
    checkedAt: new Date().toISOString(),
    ok: blocking.length === 0,
    checks,
    existingInspectionSheets: existingCore,
    plannedWasteSheets: planned,
    permissionSheetAudit: permissionAudit,
    note: 'این گزارش فقط بررسی می‌کند. هیچ شیت، سلول، مجوز یا داده‌ای ایجاد یا تغییر داده نشده است.'
  };
}



/**
 * Read-only post-provisioning audit. It verifies the four waste sheets,
 * their fixed/dynamic schemas, existing permissions, and module lifecycle.
 * It never creates, renames, clears, formats, or edits any sheet or row.
 */
function moduleStoragePostflight() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('فایل Google Sheets متصل به پروژه پیدا نشد.');

  const preflight = moduleMigrationPreflight();
  const checks = preflight.checks.slice();
  const addCheck = (id, ok, detail) => checks.push({
    id, ok: Boolean(ok), detail: String(detail || '')
  });

  const modules = moduleRegistry_();
  const byId = Object.fromEntries(modules.map(item => [item.id, item]));
  const inspector = byId['special-inspector'];
  const aluminum = byId['waste-aluminum'];
  const tanks = byId['waste-tanks'];
  const lifecycleSafe = !!inspector && inspector.enabled === true &&
    inspector.lifecycle === 'active' &&
    !!aluminum && aluminum.enabled === false && aluminum.lifecycle === 'planned' &&
    !!tanks && tanks.enabled === false && tanks.lifecycle === 'planned';
  addCheck('module-lifecycle-safety', lifecycleSafe,
    lifecycleSafe
      ? 'ماژول بازرسان ویژه فعال است و دو ماژول ضایعات غیرفعال و در وضعیت planned باقی مانده‌اند.'
      : 'وضعیت فعال‌سازی یا چرخه عمر ماژول‌ها با وضعیت ایمن مورد انتظار مطابقت ندارد.');

  const storage = [
    { moduleId: 'waste-aluminum', reportName: 'گزارش ضایعات آلومینیوم', archiveName: 'بایگانی ضایعات آلومینیوم' },
    { moduleId: 'waste-tanks', reportName: 'گزارش ضایعات مخازن', archiveName: 'بایگانی ضایعات مخازن' }
  ].map(item => {
    const report = ss.getSheetByName(item.reportName);
    const archive = ss.getSheetByName(item.archiveName);
    let schemaValid = false;
    let schemaError = '';
    let reportHeaders = [];
    let archiveHeaders = [];
    if (!report || !archive) {
      schemaError = 'هر دو شیت گزارش و بایگانی باید موجود باشند.';
    } else {
      try {
        const pair = validateWasteSheetPair_(report, archive, byId[item.moduleId]);
        schemaValid = true;
        reportHeaders = pair.reportSchema.headers;
        archiveHeaders = pair.archiveSchema.headers;
      } catch (error) {
        schemaError = String(error && error.message || error);
      }
    }
    return {
      moduleId: item.moduleId,
      schemaValid,
      schemaError,
      fixedColumnCount: WASTE_FIXED_HEADERS_.length,
      dynamicCauseColumns: Math.max(0, reportHeaders.length - WASTE_FIXED_HEADERS_.length),
      report: {
        name: item.reportName,
        exists: Boolean(report),
        lastRow: report ? report.getLastRow() : 0,
        lastColumn: report ? report.getLastColumn() : 0,
        headers: reportHeaders
      },
      archive: {
        name: item.archiveName,
        exists: Boolean(archive),
        lastRow: archive ? archive.getLastRow() : 0,
        lastColumn: archive ? archive.getLastColumn() : 0,
        headers: archiveHeaders
      }
    };
  });
  const storageSafe = storage.every(item => item.schemaValid);
  addCheck('waste-storage-postflight', storageSafe,
    storageSafe
      ? 'هر چهار شیت ضایعات موجودند؛ ترتیب ستون‌های ثابت و تطابق مجموعه ستون‌های پویا معتبر است.'
      : 'حداقل یک شیت ضایعات موجود نیست یا ساختار گزارش و بایگانی آن معتبر نیست.');

  const permissionAudit = preflight.permissionSheetAudit;
  addCheck('module-permissions-preserved', !!permissionAudit && permissionAudit.ok,
    permissionAudit && permissionAudit.ok
      ? 'ساختار و ردیف‌های مجوزهای موجود معتبرند؛ این ممیزی هیچ مجوزی را تغییر نداده است.'
      : 'ممیزی فقط‌خواندنی مجوزهای ماژول خطا دارد؛ هیچ تغییری انجام نشد.');

  return {
    readOnly: true,
    ok: checks.every(item => item.ok),
    spreadsheetName: ss.getName(),
    checkedAt: new Date().toISOString(),
    checks,
    modules: modules.map(item => ({
      id: item.id,
      title: item.title,
      enabled: item.enabled,
      lifecycle: item.lifecycle
    })),
    wasteStorage: storage,
    permissionSheetAudit: permissionAudit,
    existingInspectionSheets: preflight.existingInspectionSheets,
    note: 'این ممیزی فقط‌خواندنی است و هیچ شیت، سلول، مجوز یا داده‌ای را ایجاد یا تغییر نمی‌دهد.'
  };
}

/** Convenience runner: prints the complete read-only preflight report to the execution log. */
function showModuleMigrationPreflight() {
  const result = moduleMigrationPreflight();
  Logger.log(JSON.stringify(result, null, 2));
}
