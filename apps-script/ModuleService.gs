/**
 * Central module registry and explicit per-user module permissions.
 * This file is additive: legacy endpoints remain unchanged.
 * The permission sheet is created only by the explicit admin migration action.
 */
const MODULE_PERMISSION_SHEET_ = 'مجوزهای ماژول';
const MODULE_PERMISSION_HEADERS_ = [
  'نام کاربری', 'شناسه ماژول', 'مجوزها (JSON)', 'فعال',
  'به‌روزرسانی‌کننده', 'زمان به‌روزرسانی'
];
const MODULE_CAPABILITIES_ = [
  'entry', 'history', 'reports', 'dashboard',
  'base-data', 'archive', 'edit-own', 'edit-any'
];

function moduleRegistry_() {
  return [
    {
      id: 'special-inspector',
      slug: 'special-inspector',
      title: 'گزارش بازرسان ویژه',
      kind: 'inspection',
      templateId: 'inspection-v1',
      dataNamespace: 'special_inspector',
      reportSheet: CFG.REPORTS,
      archiveSheet: CFG.ARCHIVE,
      enabled: true,
      lifecycle: 'active',
      sortOrder: 10
    },
    {
      id: 'waste-aluminum',
      slug: 'waste-aluminum',
      title: 'گزارش ضایعات آلومینیوم',
      kind: 'waste',
      templateId: 'waste-v1',
      dataNamespace: 'waste_aluminum',
      reportSheet: 'گزارش ضایعات آلومینیوم',
      archiveSheet: 'بایگانی ضایعات آلومینیوم',
      enabled: false,
      lifecycle: 'planned',
      sortOrder: 20
    },
    {
      id: 'waste-tanks',
      slug: 'waste-tanks',
      title: 'گزارش ضایعات مخازن',
      kind: 'waste',
      templateId: 'waste-v1',
      dataNamespace: 'waste_tanks',
      reportSheet: 'گزارش ضایعات مخازن',
      archiveSheet: 'بایگانی ضایعات مخازن',
      enabled: false,
      lifecycle: 'planned',
      sortOrder: 30
    }
  ];
}

function modulePermissionSheet_(createIfMissing) {
  const ss = SpreadsheetApp.getActive();
  if (!ss) throw new Error('فایل Google Sheets متصل به پروژه پیدا نشد.');
  let sh = ss.getSheetByName(MODULE_PERMISSION_SHEET_);
  if (!sh && createIfMissing === true) {
    sh = ss.insertSheet(MODULE_PERMISSION_SHEET_);
    sh.getRange(1, 1, 1, MODULE_PERMISSION_HEADERS_.length)
      .setValues([MODULE_PERMISSION_HEADERS_]);
    sh.setRightToLeft(true);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, MODULE_PERMISSION_HEADERS_.length)
      .setFontWeight('bold').setWrap(true);
  }
  return sh;
}

function moduleParseCapabilities_(value) {
  let parsed = [];
  try {
    parsed = Array.isArray(value) ? value : JSON.parse(String(value || '[]'));
  } catch (error) {
    throw new Error('ساختار مجوزهای ماژول در شیت معتبر نیست؛ تغییر متوقف شد.');
  }
  if (!Array.isArray(parsed)) throw new Error('فهرست مجوزهای ماژول باید آرایه باشد.');
  const clean = [...new Set(parsed.map(x => String(x || '').trim()).filter(Boolean))];
  const invalid = clean.filter(x => MODULE_CAPABILITIES_.indexOf(x) < 0);
  if (invalid.length) throw new Error('مجوز ناشناخته است: ' + invalid.join('، '));
  return clean;
}

function moduleLegacyCapabilities_(role, moduleId) {
  if (moduleId !== 'special-inspector') return [];
  const normalized = normalizeRole_(role);
  if (normalized === 'admin') {
    return ['history', 'reports', 'dashboard', 'base-data', 'archive', 'edit-any'];
  }
  if (normalized === 'inspector') {
    return ['entry', 'history', 'reports', 'dashboard', 'edit-own'];
  }
  return [];
}

function moduleCapabilitiesForUser_(user, moduleId, sheet) {
  const module = moduleRegistry_().find(x => x.id === moduleId);
  if (!module || !module.enabled) return [];
  if (!sheet) return moduleLegacyCapabilities_(user.role, moduleId);

  const rows = sheet.getDataRange().getValues();
  const matches = rows.slice(1).filter(row =>
    String(row[0] || '').trim() === String(user.username || '').trim() &&
    String(row[1] || '').trim() === moduleId &&
    (row[3] === true || String(row[3]).toUpperCase() === 'TRUE')
  );
  if (matches.length > 1) throw new Error('برای این کاربر و ماژول، چند ردیف مجوز تکراری وجود دارد.');
  return matches.length ? moduleParseCapabilities_(matches[0][2]) : [];
}

function getModuleRegistry(token) {
  const user = session_(token);
  const permissionSheet = modulePermissionSheet_(false);
  return {
    schemaVersion: 1,
    permissionSource: permissionSheet ? 'explicit-user-grants' : 'legacy-compatibility',
    modules: moduleRegistry_().map(module => {
      const grants = moduleCapabilitiesForUser_(user, module.id, permissionSheet);
      return {
        ...module,
        grantedCapabilities: grants,
        available: module.enabled && grants.length > 0
      };
    }).sort((a, b) => a.sortOrder - b.sortOrder)
  };
}

function getModuleAppData(token, moduleId) {
  const user = session_(token);
  moduleId = String(moduleId || '').trim();
  const module = moduleRegistry_().find(x => x.id === moduleId);
  if (!module) throw new Error('شناسه ماژول معتبر نیست.');
  if (!module.enabled) throw new Error('این بخش هنوز آماده بهره‌برداری نیست.');
  const permissionSheet = modulePermissionSheet_(false);
  const grants = moduleCapabilitiesForUser_(user, moduleId, permissionSheet);
  if (!grants.some(x => ['entry', 'history', 'reports', 'dashboard'].includes(x))) {
    throw new Error('برای این بخش مجوز دسترسی ندارید.');
  }
  if (moduleId === 'special-inspector') return getAppDataForUser_(user);
  throw new Error('سرویس داده این ماژول هنوز پیاده‌سازی نشده است.');
}

function migrateLegacyModulePermissions(token) {
  const user = session_(token);
  if (normalizeRole_(user.role) !== 'admin') throw new Error('فقط مدیر سیستم مجاز به اجرای مهاجرت مجوزهاست.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('سامانه هم‌زمان در حال پردازش است؛ کمی بعد دوباره تلاش کنید.');
  try {
    const ss = SpreadsheetApp.getActive();
    const users = ss.getSheetByName(CFG.USERS);
    if (!users) throw new Error('شیت کاربران پیدا نشد؛ مهاجرت انجام نشد.');

    let permissionSheet = ss.getSheetByName(MODULE_PERMISSION_SHEET_);
    if (permissionSheet) {
      const lastRow = permissionSheet.getLastRow();
      if (lastRow > 1) throw new Error('شیت مجوزهای ماژول از قبل دارای داده است؛ مهاجرت خودکار برای جلوگیری از بازنویسی متوقف شد.');
      if (lastRow === 0) {
        permissionSheet.getRange(1, 1, 1, MODULE_PERMISSION_HEADERS_.length)
          .setValues([MODULE_PERMISSION_HEADERS_]);
        permissionSheet.setRightToLeft(true);
        permissionSheet.setFrozenRows(1);
        permissionSheet.getRange(1, 1, 1, MODULE_PERMISSION_HEADERS_.length)
          .setFontWeight('bold').setWrap(true);
      } else {
        const headers = permissionSheet.getRange(1, 1, 1, MODULE_PERMISSION_HEADERS_.length).getDisplayValues()[0];
        if (JSON.stringify(headers) !== JSON.stringify(MODULE_PERMISSION_HEADERS_)) {
          throw new Error('سرستون‌های شیت مجوزهای ماژول متفاوت است؛ مهاجرت متوقف شد.');
        }
      }
    } else {
      permissionSheet = modulePermissionSheet_(true);
    }

    const values = users.getDataRange().getValues();
    const rows = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const username = String(row[0] || '').trim();
      if (!username || !isUserActive_(row[5])) continue;
      const role = normalizeRole_(row[2]);
      const capabilities = moduleLegacyCapabilities_(role, 'special-inspector');
      if (!capabilities.length) continue;
      rows.push([
        username,
        'special-inspector',
        JSON.stringify(capabilities),
        true,
        String(user.username),
        new Date()
      ]);
    }
    if (rows.length) {
      permissionSheet.getRange(permissionSheet.getLastRow() + 1, 1, rows.length, MODULE_PERMISSION_HEADERS_.length)
        .setValues(rows);
    }
    return {
      migrated: true,
      readOnly: false,
      usersGranted: rows.length,
      moduleId: 'special-inspector',
      newModulesRemainDenied: true,
      message: 'مجوزهای قبلی فقط برای حفظ دسترسی فعلی بازرسان به‌صورت صریح ثبت شدند؛ برای ماژول‌های جدید هیچ مجوزی ایجاد نشد.'
    };
  } finally {
    lock.releaseLock();
  }
}

function getUserModulePermissions(token, username) {
  const user = session_(token);
  if (normalizeRole_(user.role) !== 'admin') throw new Error('فقط مدیر سیستم مجاز به مشاهده مجوز کاربران است.');
  username = String(username || '').trim();
  if (!username) throw new Error('نام کاربری مشخص نشده است.');
  const sh = modulePermissionSheet_(false);
  if (!sh) return { username, grants: [] };
  const rows = sh.getDataRange().getValues().slice(1).filter(row => String(row[0] || '').trim() === username);
  return {
    username,
    grants: rows.map(row => ({
      moduleId: String(row[1] || ''),
      capabilities: moduleParseCapabilities_(row[2]),
      active: row[3] === true || String(row[3]).toUpperCase() === 'TRUE'
    }))
  };
}

function setUserModulePermissions(token, username, moduleId, capabilities) {
  const user = session_(token);
  if (normalizeRole_(user.role) !== 'admin') throw new Error('فقط مدیر سیستم مجاز به تغییر مجوز کاربران است.');
  username = String(username || '').trim();
  moduleId = String(moduleId || '').trim();
  if (!username) throw new Error('نام کاربری مشخص نشده است.');
  const module = moduleRegistry_().find(x => x.id === moduleId);
  if (!module || !module.enabled) throw new Error('امکان اعطای مجوز برای ماژول غیرفعال یا آماده‌نشده وجود ندارد.');

  const grants = moduleParseCapabilities_(capabilities);
  const users = SpreadsheetApp.getActive().getSheetByName(CFG.USERS);
  if (!users || !users.getDataRange().getDisplayValues().slice(1).some(row => String(row[0] || '').trim() === username)) {
    throw new Error('کاربر موردنظر پیدا نشد.');
  }
  const sh = modulePermissionSheet_(false);
  if (!sh || sh.getLastRow() < 1) throw new Error('ابتدا مهاجرت یک‌باره مجوزهای فعلی را با عملیات مدیر اجرا کنید.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('سامانه هم‌زمان در حال پردازش است؛ کمی بعد دوباره تلاش کنید.');
  try {
    const rows = sh.getDataRange().getValues();
    const matches = [];
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === username && String(rows[i][1] || '').trim() === moduleId) matches.push(i + 1);
    }
    if (matches.length > 1) throw new Error('ردیف مجوز تکراری است؛ ابتدا داده‌ها را بررسی کنید.');
    const values = [[username, moduleId, JSON.stringify(grants), true, String(user.username), new Date()]];
    if (matches.length === 1) sh.getRange(matches[0], 1, 1, MODULE_PERMISSION_HEADERS_.length).setValues(values);
    else sh.getRange(sh.getLastRow() + 1, 1, 1, MODULE_PERMISSION_HEADERS_.length).setValues(values);
    return { saved: true, username, moduleId, capabilities: grants };
  } finally {
    lock.releaseLock();
  }
}
