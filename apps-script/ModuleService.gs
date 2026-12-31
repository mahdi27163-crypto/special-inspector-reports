/**
 * Central module registry and explicit per-user module permissions.
 * This file is additive: legacy endpoints remain unchanged.
 * The permission sheet is created only by the explicit admin migration action.
 */
// Single namespaced configuration object prevents global lexical-name collisions
// across Apps Script files, which share one project-wide global scope.
const MODULE_CONFIG_ = Object.freeze({
  PERMISSION_SHEET: 'مجوزهای ماژول',
  PERMISSION_HEADERS: Object.freeze([
    'نام کاربری', 'شناسه ماژول', 'مجوزها (JSON)', 'فعال',
    'به‌روزرسانی‌کننده', 'زمان به‌روزرسانی'
  ]),
  CAPABILITIES: Object.freeze([
    'entry', 'history', 'reports', 'dashboard',
    'base-data', 'archive', 'edit-own', 'edit-any'
  ]),
  BASE_EXTENSION_START: 9,
  BASE_EXTENSION_HEADERS: Object.freeze([
    'شناسه ماژول', 'گروه اطلاعات', 'کد', 'عنوان', 'ترتیب', 'فعال'
  ]),
  BASE_GROUPS: Object.freeze(['stations', 'machines', 'parts', 'causes', 'customers', 'products']),
  BASE_SHARED_SCOPE: 'shared',
  BASE_EMPTY_OVERRIDE_CODE: '__empty_override__'
});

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
  let sh = ss.getSheetByName(MODULE_CONFIG_.PERMISSION_SHEET);
  if (!sh && createIfMissing === true) {
    sh = ss.insertSheet(MODULE_CONFIG_.PERMISSION_SHEET);
    sh.getRange(1, 1, 1, MODULE_CONFIG_.PERMISSION_HEADERS.length)
      .setValues([MODULE_CONFIG_.PERMISSION_HEADERS]);
    sh.setRightToLeft(true);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, MODULE_CONFIG_.PERMISSION_HEADERS.length)
      .setFontWeight('bold').setWrap(true);
  }
  if (sh && sh.getLastRow() >= 1) {
    const headers = sh.getRange(1, 1, 1, MODULE_CONFIG_.PERMISSION_HEADERS.length).getDisplayValues()[0];
    if (JSON.stringify(headers) !== JSON.stringify(MODULE_CONFIG_.PERMISSION_HEADERS)) {
      throw new Error('سرستون‌های شیت مجوزهای ماژول معتبر نیست؛ هیچ دسترسی تغییر داده نشد.');
    }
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
  const invalid = clean.filter(x => MODULE_CONFIG_.CAPABILITIES.indexOf(x) < 0);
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

/**
 * Read-only audit of the explicit module-permission sheet.
 * Existing rows are authoritative: this helper never repairs or rewrites them.
 */
function moduleInspectPermissionRows_(permissionSheet, usersSheet) {
  const result = {
    ok: true,
    state: 'missing',
    rowCount: 0,
    validRows: 0,
    activeRows: 0,
    errors: []
  };
  if (!permissionSheet) return result;

  const lastRow = permissionSheet.getLastRow();
  if (lastRow === 0) {
    result.state = 'empty';
    return result;
  }

  const expectedHeaders = MODULE_CONFIG_.PERMISSION_HEADERS;
  const headers = permissionSheet.getRange(1, 1, 1, expectedHeaders.length)
    .getDisplayValues()[0].map(value => String(value || '').trim());
  if (JSON.stringify(headers) !== JSON.stringify(expectedHeaders)) {
    result.ok = false;
    result.state = 'invalid';
    result.errors.push('سرستون‌های شیت مجوزهای ماژول با ساختار مصوب مطابقت ندارند.');
    return result;
  }

  if (lastRow === 1) {
    result.state = 'header-only';
    return result;
  }

  const userNames = new Set();
  if (usersSheet && usersSheet.getLastRow() >= 2) {
    usersSheet.getRange(2, 1, usersSheet.getLastRow() - 1, 1)
      .getDisplayValues().forEach(row => {
        const name = String(row[0] || '').trim();
        if (name) userNames.add(name.toLocaleLowerCase());
      });
  }

  const registry = moduleRegistry_();
  const moduleById = new Map(registry.map(module => [module.id, module]));
  const width = Math.max(expectedHeaders.length, permissionSheet.getLastColumn());
  const values = permissionSheet.getRange(2, 1, lastRow - 1, width).getValues();
  const seen = new Set();

  values.forEach((row, index) => {
    const sheetRow = index + 2;
    const hasData = row.some(value => value !== '' && value !== null);
    if (!hasData) return;
    result.rowCount++;

    const fields = row.slice(0, expectedHeaders.length);
    const [rawUsername, rawModuleId, rawCapabilities, rawActive] = fields;
    const username = String(rawUsername || '').trim();
    const moduleId = String(rawModuleId || '').trim();

    if (row.slice(expectedHeaders.length).some(value => value !== '' && value !== null)) {
      result.errors.push('ردیف ' + sheetRow + ': داده خارج از شش ستون مجاز وجود دارد.');
    }
    if (!username) result.errors.push('ردیف ' + sheetRow + ': نام کاربری خالی است.');
    else if (!userNames.has(username.toLocaleLowerCase())) {
      result.errors.push('ردیف ' + sheetRow + ': کاربر «' + username + '» در شیت کاربران وجود ندارد.');
    }

    const module = moduleById.get(moduleId);
    if (!module) result.errors.push('ردیف ' + sheetRow + ': شناسه ماژول «' + moduleId + '» ناشناخته است.');

    const key = username.toLocaleLowerCase() + '::' + moduleId;
    if (username && moduleId && seen.has(key)) {
      result.errors.push('ردیف ' + sheetRow + ': ترکیب نام کاربری و شناسه ماژول تکراری است.');
    } else if (username && moduleId) {
      seen.add(key);
    }

    let capabilities = null;
    try {
      capabilities = Array.isArray(rawCapabilities)
        ? rawCapabilities
        : JSON.parse(String(rawCapabilities || ''));
      if (!Array.isArray(capabilities)) throw new Error('not-array');
      const normalized = capabilities.map(value => String(value || '').trim());
      if (normalized.some(value => !value)) throw new Error('blank-capability');
      if (new Set(normalized).size !== normalized.length) throw new Error('duplicate-capability');
      const unknown = normalized.filter(value => MODULE_CONFIG_.CAPABILITIES.indexOf(value) < 0);
      if (unknown.length) throw new Error('unknown-capability');
    } catch (error) {
      result.errors.push('ردیف ' + sheetRow + ': JSON یا فهرست مجوزها معتبر نیست.');
    }

    let active = null;
    if (rawActive === true || rawActive === 1 || String(rawActive).trim().toUpperCase() === 'TRUE') {
      active = true;
      result.activeRows++;
    } else if (rawActive === false || rawActive === 0 || String(rawActive).trim().toUpperCase() === 'FALSE') {
      active = false;
    } else {
      result.errors.push('ردیف ' + sheetRow + ': مقدار ستون فعال باید TRUE یا FALSE باشد.');
    }

    if (module && module.kind === 'waste' && module.enabled !== true && active === true) {
      result.errors.push('ردیف ' + sheetRow + ': برای ماژول ضایعات غیرفعال مجوز فعال ثبت شده است.');
    }

    if (!result.errors.some(message => message.indexOf('ردیف ' + sheetRow + ':') === 0)) {
      result.validRows++;
    }
  });

  result.ok = result.errors.length === 0;
  result.state = result.ok ? (result.rowCount ? 'existing-valid' : 'header-only') : 'invalid';
  if (result.errors.length > 25) {
    result.errors = result.errors.slice(0, 25).concat(['نمایش خطاها به ۲۵ مورد اول محدود شده است.']);
  }
  return result;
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

    const values = users.getDataRange().getValues();
    const seenUsernames = new Set();
    for (let i = 1; i < values.length; i++) {
      const username = String(values[i][0] || '').trim();
      if (!username) continue;
      const key = username.toLocaleLowerCase();
      if (seenUsernames.has(key)) {
        throw new Error('نام کاربری تکراری یا غیرقابل‌تمایز وجود دارد؛ ابتدا شیت کاربران را اصلاح کنید. مهاجرت هیچ تغییری انجام نداد.');
      }
      seenUsernames.add(key);
    }

    let permissionSheet = ss.getSheetByName(MODULE_CONFIG_.PERMISSION_SHEET);
    if (permissionSheet) {
      const audit = moduleInspectPermissionRows_(permissionSheet, users);
      if (!audit.ok) {
        throw new Error('شیت مجوزهای موجود معتبر نیست؛ برای جلوگیری از تغییر یا از دست رفتن مجوزها مهاجرت متوقف شد: ' + audit.errors.join(' | '));
      }
      if (audit.state === 'existing-valid') {
        return {
          migrated: false,
          alreadyMigrated: true,
          noChanges: true,
          readOnly: true,
          preservedRows: audit.rowCount,
          validRows: audit.validRows,
          activeRows: audit.activeRows,
          newModulesRemainDenied: true,
          message: 'مجوزهای موجود معتبر هستند و بدون هیچ تغییری حفظ شدند. مهاجرت اولیه دوباره اجرا نشد.'
        };
      }
      if (audit.state === 'empty') {
        permissionSheet.getRange(1, 1, 1, MODULE_CONFIG_.PERMISSION_HEADERS.length)
          .setValues([MODULE_CONFIG_.PERMISSION_HEADERS]);
        permissionSheet.setRightToLeft(true);
        permissionSheet.setFrozenRows(1);
        permissionSheet.getRange(1, 1, 1, MODULE_CONFIG_.PERMISSION_HEADERS.length)
          .setFontWeight('bold').setWrap(true);
      }
    } else {
      permissionSheet = modulePermissionSheet_(true);
    }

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
      permissionSheet.getRange(permissionSheet.getLastRow() + 1, 1, rows.length, MODULE_CONFIG_.PERMISSION_HEADERS.length)
        .setValues(rows);
    }
    return {
      migrated: true,
      alreadyMigrated: false,
      noChanges: false,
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
    if (matches.length === 1) sh.getRange(matches[0], 1, 1, MODULE_CONFIG_.PERMISSION_HEADERS.length).setValues(values);
    else sh.getRange(sh.getLastRow() + 1, 1, 1, MODULE_CONFIG_.PERMISSION_HEADERS.length).setValues(values);
    return { saved: true, username, moduleId, capabilities: grants };
  } finally {
    lock.releaseLock();
  }
}


// Only waste-specific lists are stored after the eight immutable legacy columns.
// Shifts, inspectors, operators, defects, customers and products always come from readBase_().

function moduleValidateBaseData_(input){
 if(!input||typeof input!=='object'||Array.isArray(input))throw new Error('ساختار اطلاعات تکمیلی ضایعات معتبر نیست.');
 const out={};MODULE_CONFIG_.BASE_GROUPS.forEach(group=>{
  if(!Array.isArray(input[group]))throw new Error('فهرست '+group+' باید آرایه باشد.');
  const values=input[group].map(x=>String(x==null?'':x).trim()).filter(Boolean);
  if(values.some(x=>x.length>200))throw new Error('یکی از مقادیر اطلاعات پایه بیش از حد مجاز طولانی است.');
  const keys=values.map(x=>x.toLocaleLowerCase());if(new Set(keys).size!==keys.length)throw new Error('در فهرست '+group+' مقدار تکراری وجود دارد.');
  out[group]=values;
 });return out;
}

function readModuleBaseData_(moduleId) {
  const module = wasteModuleDefinition_(moduleId);
  const sh = SpreadsheetApp.getActive().getSheetByName(CFG.BASE);
  if (!sh) throw new Error('شیت اطلاعات پایه پیدا نشد.');

  const base = readBase_();
  const result = {
    shifts: base.shifts || [],
    inspectors: base.inspectors || [],
    operators: base.operators || [],
    defects: base.defects || [],
    customers: base.customers || [],
    availableCustomers: base.customers || [],
    products: base.products || [],
    availableProducts: base.products || [],
    stations: [],
    machines: [],
    parts: [],
    causes: []
  };

  if (sh.getLastColumn() < MODULE_CONFIG_.BASE_EXTENSION_START || sh.getLastRow() < 1) return result;
  const headers = sh.getRange(1, MODULE_CONFIG_.BASE_EXTENSION_START, 1, MODULE_CONFIG_.BASE_EXTENSION_HEADERS.length)
    .getDisplayValues()[0].map(String);
  if (headers.every(value => !value.trim())) return result;
  if (JSON.stringify(headers) !== JSON.stringify(MODULE_CONFIG_.BASE_EXTENSION_HEADERS)) {
    throw new Error('ساختار ستون‌های افزوده اطلاعات پایه معتبر نیست؛ خواندن متوقف شد.');
  }
  if (sh.getLastRow() < 2) return result;

  const rows = sh.getRange(2, MODULE_CONFIG_.BASE_EXTENSION_START, sh.getLastRow() - 1, MODULE_CONFIG_.BASE_EXTENSION_HEADERS.length).getValues();
  const wasteModuleIds = moduleRegistry_().filter(item => item.kind === 'waste').map(item => item.id);
  const emptyLists = () => ({ stations: [], machines: [], parts: [], causes: [], customers: [], products: [] });
  const buckets = { shared: emptyLists(), [module.id]: emptyLists() };
  const hasActiveScope = {
    shared: { stations: false, machines: false, parts: false, causes: false, customers: false, products: false },
    [module.id]: { stations: false, machines: false, parts: false, causes: false, customers: false, products: false }
  };
  const latestBatch = { shared: {}, [module.id]: {} };

  rows.forEach(row => {
    const scope = String(row[0] || '').trim();
    if (!scope) {
      if (row.some(value => value !== '' && value !== null)) {
        throw new Error('ردیف ناقصی در ستون‌های افزوده اطلاعات پایه وجود دارد؛ خواندن متوقف شد.');
      }
      return;
    }
    if (scope !== MODULE_CONFIG_.BASE_SHARED_SCOPE && wasteModuleIds.indexOf(scope) < 0) {
      throw new Error('ردیف اطلاعات تکمیلی با دامنه ناشناخته وجود دارد؛ خواندن متوقف شد.');
    }

    const group = String(row[1] || '').trim();
    if (MODULE_CONFIG_.BASE_GROUPS.indexOf(group) < 0) throw new Error('گروه اطلاعات پایه ناشناخته است: ' + group);
    if (scope !== MODULE_CONFIG_.BASE_SHARED_SCOPE && scope !== module.id) return;

    const active = row[5] === true || String(row[5]).toUpperCase() === 'TRUE';
    if (!active) return;
    hasActiveScope[scope][group] = true;

    const code = String(row[2] || '').trim();
    const isBatch = /^__batch__:.+$/.test(code);
    const isEmptyBatch = /^__empty_override__:.+$/.test(code);
    if (isBatch || isEmptyBatch) latestBatch[scope][group] = code;

    const value = String(row[3] || '').trim();
    if (!value && (code === MODULE_CONFIG_.BASE_EMPTY_OVERRIDE_CODE || isEmptyBatch)) return;
    if (!value) throw new Error('ردیف فعال اطلاعات پایه مقدار معتبری ندارد؛ خواندن متوقف شد.');
    buckets[scope][group].push({ value, sortOrder: Number(row[4]) || 0, code });
  });

  MODULE_CONFIG_.BASE_GROUPS.forEach(group => {
    const selectedScope = hasActiveScope[module.id][group] ? module.id : MODULE_CONFIG_.BASE_SHARED_SCOPE;
    const allRows = buckets[selectedScope][group];
    const batchCode = latestBatch[selectedScope][group];
    const selected = (batchCode ? allRows.filter(item => item.code === batchCode) : allRows)
      .sort((left, right) => left.sortOrder - right.sortOrder);

    const seen = new Set();
    selected.forEach(item => {
      const key = item.value.toLocaleLowerCase();
      if (seen.has(key)) throw new Error('در فهرست ' + group + ' دامنه ' + selectedScope + ' مقدار تکراری وجود دارد.');
      seen.add(key);
    });
    const values = selected.map(item => item.value);

    if (group === 'products' || group === 'customers') {
      const allowed = new Set(values.map(value => value.toLocaleLowerCase()));
      const available = group === 'products' ? result.availableProducts : result.availableCustomers;
      result[group] = hasActiveScope[selectedScope][group]
        ? available.filter(item => allowed.has(String(item.title || '').trim().toLocaleLowerCase()))
        : available.slice();
    } else {
      result[group] = values;
    }
  });

  return result;
}
function getModuleBaseData(token, moduleId) {
  const user = session_(token);
  moduleId = String(moduleId || '').trim();
  const module = moduleRegistry_().find(item => item.id === moduleId);
  if (!module) throw new Error('شناسه ماژول معتبر نیست.');
  if (!module.enabled) throw new Error('این بخش هنوز آماده بهره‌برداری نیست.');
  const permissionSheet = modulePermissionSheet_(false);
  const grants = moduleCapabilitiesForUser_(user, moduleId, permissionSheet);
  if (grants.indexOf('base-data') < 0) throw new Error('برای مشاهده اطلاعات پایه این ماژول مجوز ندارید.');
  return moduleId === 'special-inspector' ? readBase_() : readModuleBaseData_(moduleId);
}

function saveModuleBaseData(token, moduleId, input) {
  const user = session_(token);
  if (normalizeRole_(user.role) !== 'admin') throw new Error('فقط مدیر سیستم مجاز به ویرایش اطلاعات پایه است.');

  moduleId = String(moduleId || '').trim();
  const module = moduleRegistry_().find(item => item.id === moduleId);
  if (!module || module.kind !== 'waste') throw new Error('این عملیات فقط برای اطلاعات تکمیلی ماژول‌های ضایعات مجاز است.');
  if (!module.enabled) throw new Error('تا زمان فعال‌سازی رسمی ماژول، ویرایش فهرست‌های ضایعات مجاز نیست.');

  const grants = moduleCapabilitiesForUser_(user, moduleId, modulePermissionSheet_(false));
  if (!grants.includes('base-data')) throw new Error('برای ویرایش اطلاعات پایه این ماژول مجوز ندارید.');

  const clean = moduleValidateBaseData_(input);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('سامانه هم‌زمان در حال پردازش است؛ کمی بعد دوباره تلاش کنید.');

  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(CFG.BASE);
    if (!sh) throw new Error('شیت اطلاعات پایه پیدا نشد.');

    const shared = readBase_();
    const validProducts = new Set((shared.products || []).map(item => String(item.title || '').trim().toLocaleLowerCase()));
    const validCustomers = new Set((shared.customers || []).map(item => String(item.title || '').trim().toLocaleLowerCase()));
    if (clean.products.some(value => !validProducts.has(value.toLocaleLowerCase()))) {
      throw new Error('فهرست محصولات این ماژول فقط می‌تواند از محصولات موجود در اطلاعات پایه مشترک انتخاب شود.');
    }
    if (clean.customers.some(value => !validCustomers.has(value.toLocaleLowerCase()))) {
      throw new Error('فهرست مشتریان این ماژول فقط می‌تواند از مشتریان موجود در اطلاعات پایه مشترک انتخاب شود.');
    }

    const headerRange = sh.getRange(1, MODULE_CONFIG_.BASE_EXTENSION_START, 1, MODULE_CONFIG_.BASE_EXTENSION_HEADERS.length);
    const headers = headerRange.getDisplayValues()[0].map(String);
    let needsHeader = false;
    if (headers.every(value => !value.trim())) {
      const lastRow = sh.getLastRow();
      if (lastRow >= 2) {
        const extensionData = sh.getRange(2, MODULE_CONFIG_.BASE_EXTENSION_START, lastRow - 1, MODULE_CONFIG_.BASE_EXTENSION_HEADERS.length).getValues();
        if (extensionData.some(row => row.some(value => value !== '' && value !== null))) {
          throw new Error('در ستون‌های افزوده داده‌ای بدون سرستون وجود دارد؛ ذخیره متوقف شد.');
        }
      }
      needsHeader = true;
    } else if (JSON.stringify(headers) !== JSON.stringify(MODULE_CONFIG_.BASE_EXTENSION_HEADERS)) {
      throw new Error('ستون‌های افزوده اطلاعات پایه با الگوی ماژول سازگار نیستند؛ هیچ داده‌ای تغییر نکرد.');
    }

    const lastRow = sh.getLastRow();
    const existing = !needsHeader && lastRow >= 2
      ? sh.getRange(2, MODULE_CONFIG_.BASE_EXTENSION_START, lastRow - 1, MODULE_CONFIG_.BASE_EXTENSION_HEADERS.length).getValues()
      : [];
    const validWasteIds = moduleRegistry_().filter(item => item.kind === 'waste').map(item => item.id);

    existing.forEach(row => {
      const scope = String(row[0] || '').trim();
      if (!scope) {
        if (row.some(value => value !== '' && value !== null)) {
          throw new Error('ردیف ناقصی در ستون‌های افزوده اطلاعات پایه وجود دارد؛ ذخیره متوقف شد.');
        }
        return;
      }
      if (scope !== MODULE_CONFIG_.BASE_SHARED_SCOPE && validWasteIds.indexOf(scope) < 0) {
        throw new Error('داده‌ای با دامنه ناشناخته در ستون‌های افزوده اطلاعات پایه وجود دارد؛ ذخیره متوقف شد.');
      }
      const group = String(row[1] || '').trim();
      if (MODULE_CONFIG_.BASE_GROUPS.indexOf(group) < 0) throw new Error('گروه اطلاعات تکمیلی ناشناخته است؛ ذخیره متوقف شد.');

      const active = row[5] === true || String(row[5]).toUpperCase() === 'TRUE';
      const value = String(row[3] || '').trim();
      const code = String(row[2] || '').trim();
      const emptyMarker = code === MODULE_CONFIG_.BASE_EMPTY_OVERRIDE_CODE || /^__empty_override__:.+$/.test(code);
      if (active && !value && !emptyMarker) throw new Error('ردیف فعال اطلاعات پایه مقدار معتبری ندارد؛ ذخیره متوقف شد.');
      if (active && value && emptyMarker) throw new Error('نشانگر فهرست خالی دارای مقدار است؛ ذخیره متوقف شد.');
    });

    // Validate the current active version and legacy fallback before appending.
    if (!needsHeader) readModuleBaseData_(moduleId);

    // One complete append-only version batch. No prior or other-module row is changed.
    const batchId = '__batch__:' + Utilities.getUuid();
    const next = [];
    MODULE_CONFIG_.BASE_GROUPS.forEach(group => {
      if (clean[group].length) {
        clean[group].forEach((value, index) => next.push([moduleId, group, batchId, value, index + 1, true]));
      } else {
        next.push([moduleId, group, '__empty_override__:' + batchId, '', 1, true]);
      }
    });

    if (needsHeader) {
      headerRange.setValues([MODULE_CONFIG_.BASE_EXTENSION_HEADERS]);
      headerRange.setFontFamily('Calibri').setFontSize(11).setFontWeight('bold')
        .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    }

    const appendAt = Math.max(2, sh.getLastRow() + 1);
    sh.getRange(appendAt, MODULE_CONFIG_.BASE_EXTENSION_START, next.length, MODULE_CONFIG_.BASE_EXTENSION_HEADERS.length).setValues(next);
    return {
      saved: true,
      scope: moduleId,
      versionedAppend: true,
      sharedAcrossWasteModules: false,
      legacySharedFallbackAvailable: true,
      counts: Object.fromEntries(MODULE_CONFIG_.BASE_GROUPS.map(group => [group, clean[group].length]))
    };
  } finally {
    lock.releaseLock();
  }
}

// -----------------------------------------------------------------------------
// Waste-module record service. Sheets are provisioned only by an explicit
// administrator action; preparation does not enable the module or grant user access.
// -----------------------------------------------------------------------------
const WASTE_FIXED_HEADERS_ = [
  'شناسه رکورد','کاربر ثبت‌کننده','تاریخ شمسی','تاریخ میلادی ISO',
  'شیفت کاری','کد اپراتور','نام اپراتور','ایستگاه','کد دستگاه',
  'قطعه / شبکه','محصول','تعداد ضایعات','جمع وزن (گرم)','توضیحات',
  'زمان ثبت','آخرین ویرایش','زمان حذف','شناسه درخواست آفلاین'
];

function wasteModuleDefinition_(moduleId) {
  const module = moduleRegistry_().find(item => item.id === String(moduleId || '').trim());
  if (!module || module.kind !== 'waste') throw new Error('شناسه ماژول ضایعات معتبر نیست.');
  return module;
}

function wasteModule_(moduleId) {
  const module = wasteModuleDefinition_(moduleId);
  if (!module.enabled) throw new Error('این ماژول هنوز فعال نشده است.');
  return module;
}

function wasteModuleGrants_(user, moduleId) {
  const sh = modulePermissionSheet_(false);
  const grants = moduleCapabilitiesForUser_(user, moduleId, sh);
  if (!grants.length) throw new Error('برای این ماژول مجوز دسترسی ندارید.');
  return grants;
}

function wasteSheetHeaders_(sh) {
  if (!sh || sh.getLastRow() < 1) return [];
  return sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getDisplayValues()[0]
    .map(value => String(value || '').trim());
}

function wasteBuildHeaders_(causes) {
  const fixed = WASTE_FIXED_HEADERS_.slice();
  const seen = new Set(fixed.map(name => String(name).trim().toLocaleLowerCase()));
  const dynamic = [];
  if (!Array.isArray(causes)) throw new Error('فهرست علت‌های ضایعات معتبر نیست.');
  causes.forEach(raw => {
    const name = String(raw === null || raw === undefined ? '' : raw).trim();
    if (!name) throw new Error('نام علت ضایعات نمی‌تواند خالی باشد.');
    const key = name.toLocaleLowerCase();
    if (seen.has(key)) throw new Error('نام علت ضایعات تکراری است یا با یکی از ستون‌های ثابت تداخل دارد: «' + name + '».');
    seen.add(key);
    dynamic.push(name);
  });
  return fixed.concat(dynamic);
}

function validateWasteSheet_(sh, module) {
  if (!sh) throw new Error('ساختار ذخیره‌سازی ماژول ایجاد نشده است؛ ابتدا راه‌اندازی صریح مدیر را اجرا کنید.');
  const headers = wasteSheetHeaders_(sh);
  if (WASTE_FIXED_HEADERS_.some((header, index) => headers[index] !== header)) {
    throw new Error('سرستون‌های ثابت شیت «' + sh.getName() + '» معتبر نیست؛ هیچ داده‌ای تغییر نکرد.');
  }
  const dynamic = headers.slice(WASTE_FIXED_HEADERS_.length);
  const seen = new Set(WASTE_FIXED_HEADERS_.map(name => name.toLocaleLowerCase()));
  dynamic.forEach(name => {
    const key = String(name || '').trim().toLocaleLowerCase();
    if (!key) throw new Error('در ستون‌های پویای علت ضایعات سرستون خالی وجود دارد.');
    if (seen.has(key)) throw new Error('سرستون «' + name + '» تکراری است یا با ستون ثابت تداخل دارد.');
    seen.add(key);
  });
  return { headers, dynamic, index: Object.fromEntries(headers.map((name, index) => [name, index])) };
}

function validateWasteSheetPair_(report, archive, module) {
  const reportSchema = validateWasteSheet_(report, module);
  const archiveSchema = validateWasteSheet_(archive, module);
  const reportKeys = reportSchema.headers.map(name => String(name).trim().toLocaleLowerCase()).sort();
  const archiveKeys = archiveSchema.headers.map(name => String(name).trim().toLocaleLowerCase()).sort();
  if (JSON.stringify(reportKeys) !== JSON.stringify(archiveKeys)) {
    throw new Error('ستون‌های شیت گزارش و بایگانی هم‌خوان نیستند؛ برای جلوگیری از جابه‌جایی یا حذف داده، عملیات متوقف شد.');
  }
  return { reportSchema, archiveSchema };
}

function initializeModuleStorage(token, moduleId) {
  const user = session_(token);
  if (normalizeRole_(user.role) !== 'admin') throw new Error('فقط مدیر سیستم می‌تواند فضای ذخیره‌سازی ماژول را راه‌اندازی کند.');
  // Storage can be prepared explicitly by an administrator while the module remains disabled.
  // All user-facing data APIs continue to use wasteModule_(), which enforces enabled=true.
  const module = wasteModuleDefinition_(moduleId);
  const ss = SpreadsheetApp.getActive();
  if (!ss) throw new Error('فایل Google Sheets متصل به پروژه پیدا نشد.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('سامانه هم‌زمان در حال پردازش است؛ کمی بعد دوباره تلاش کنید.');
  try {
    let report = ss.getSheetByName(module.reportSheet);
    let archive = ss.getSheetByName(module.archiveSheet);
    if (!!report !== !!archive) throw new Error('فقط یکی از دو شیت گزارش و بایگانی وجود دارد؛ برای جلوگیری از ساختار ناقص، راه‌اندازی متوقف شد.');
    if (report) {
      validateWasteSheetPair_(report, archive, module);
      return { initialized: true, alreadyInitialized: true, moduleId: module.id };
    }
    const base = readModuleBaseData_(module.id);
    const headers = wasteBuildHeaders_(base.causes || []);
    report = ss.insertSheet(module.reportSheet);
    try {
      archive = ss.insertSheet(module.archiveSheet);
      [report, archive].forEach(sh => {
        sh.getRange(1, 1, 1, headers.length).setValues([headers]);
        sh.setRightToLeft(true);
        sh.setFrozenRows(1);
        sh.getRange(1, 1, 1, headers.length).setFontFamily('Calibri').setFontSize(11)
          .setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
      });
    } catch (error) {
      // Do not silently leave a half-created module schema.
      if (archive && ss.getSheetByName(module.archiveSheet) === archive) ss.deleteSheet(archive);
      if (report && ss.getSheetByName(module.reportSheet) === report) ss.deleteSheet(report);
      throw error;
    }
    return { initialized: true, alreadyInitialized: false, moduleId: module.id, columns: headers.length };
  } finally {
    lock.releaseLock();
  }
}

function wasteSyncCauseColumns_(module, base) {
  const ss = SpreadsheetApp.getActive();
  const report = ss.getSheetByName(module.reportSheet);
  const archive = ss.getSheetByName(module.archiveSheet);
  const reportSchema = validateWasteSheet_(report, module);
  const archiveSchema = validateWasteSheet_(archive, module);
  // Validate every requested cause against the fixed schema before changing either sheet.
  const desiredHeaders = wasteBuildHeaders_(base.causes || []);
  const desired = desiredHeaders.slice(WASTE_FIXED_HEADERS_.length);
  const uniqueMissing = (candidates, current) => {
    const seen = new Set(current.map(name => String(name).trim().toLocaleLowerCase()));
    return candidates.filter(name => {
      const key = String(name).trim().toLocaleLowerCase();
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  };
  // Reconcile the union of current and historical cause columns in both sheets.
  // Existing columns and their data are never reordered or deleted.
  const reportMissing = uniqueMissing(archiveSchema.dynamic.concat(desired), reportSchema.dynamic);
  const archiveMissing = uniqueMissing(reportSchema.dynamic.concat(desired), archiveSchema.dynamic);
  if (reportMissing.length) {
    report.getRange(1, reportSchema.headers.length + 1, 1, reportMissing.length).setValues([reportMissing]);
  }
  if (archiveMissing.length) {
    archive.getRange(1, archiveSchema.headers.length + 1, 1, archiveMissing.length).setValues([archiveMissing]);
  }
  const reconciled = validateWasteSheetPair_(report, archive, module);
  return { report, archive, reportSchema: reconciled.reportSchema, archiveSchema: reconciled.archiveSchema };
}

function wasteSerializeRow_(schema, row) {
  const value = name => schema.index[name] === undefined ? '' : row[schema.index[name]];
  const weights = {};
  schema.dynamic.forEach(name => { weights[name] = Math.max(0, Number(value(name)) || 0); });
  const dateValue = value('تاریخ شمسی');
  return {
    id: String(value('شناسه رکورد') || ''),
    owner: String(value('کاربر ثبت‌کننده') || ''),
    date: String(dateValue || ''),
    dateISO: String(value('تاریخ میلادی ISO') || ''),
    shift: String(value('شیفت کاری') || ''),
    personCode: String(value('کد اپراتور') || ''),
    personName: String(value('نام اپراتور') || ''),
    station: String(value('ایستگاه') || ''),
    machine: String(value('کد دستگاه') || ''),
    part: String(value('قطعه / شبکه') || ''),
    product: String(value('محصول') || ''),
    quantity: Math.max(0, Number(value('تعداد ضایعات')) || 0),
    weights,
    totalWeight: Math.max(0, Number(value('جمع وزن (گرم)')) || 0),
    notes: String(value('توضیحات') || ''),
    createdAt: value('زمان ثبت'),
    updatedAt: value('آخرین ویرایش'),
    deletedAt: value('زمان حذف')
  };
}

function wasteReadRows_(sh, module, includeDeleted) {
  const schema = validateWasteSheet_(sh, module);
  if (sh.getLastRow() < 2) return [];
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, schema.headers.length).getValues();
  return values.map(row => wasteSerializeRow_(schema, row)).filter(record =>
    record.id && (includeDeleted || !record.deletedAt)
  );
}

function wasteModuleStats_(records) {
  return records.reduce((stats, record) => {
    stats.records++;
    stats.quantity += Number(record.quantity) || 0;
    stats.totalWeight += Number(record.totalWeight) || 0;
    return stats;
  }, { records: 0, quantity: 0, totalWeight: 0 });
}

function getModuleAppData(token, moduleId) {
  const user = session_(token);
  moduleId = String(moduleId || '').trim();
  const selected = moduleRegistry_().find(item => item.id === moduleId);
  if (!selected) throw new Error('شناسه ماژول معتبر نیست.');
  if (!selected.enabled) throw new Error('این ماژول هنوز فعال نشده است.');
  if (selected.id === 'special-inspector') {
    const inspectorGrants = moduleCapabilitiesForUser_(user, selected.id, modulePermissionSheet_(false));
    if (!inspectorGrants.some(value => ['entry', 'history', 'reports', 'dashboard'].includes(value))) {
      throw new Error('برای این بخش مجوز دسترسی ندارید.');
    }
    return getAppDataForUser_(user);
  }
  const module = wasteModule_(selected.id);
  const grants = wasteModuleGrants_(user, module.id);
  if (!grants.some(value => ['entry', 'history', 'reports', 'dashboard', 'archive'].includes(value))) {
    throw new Error('برای مشاهده اطلاعات این ماژول مجوز ندارید.');
  }
  const base = readModuleBaseData_(moduleId);
  const ss = SpreadsheetApp.getActive();
  const reportSheet = ss.getSheetByName(module.reportSheet);
  const archiveSheet = ss.getSheetByName(module.archiveSheet);
  if (!reportSheet || !archiveSheet) {
    throw new Error('فضای ذخیره‌سازی این ماژول کامل راه‌اندازی نشده است؛ ابتدا راه‌اندازی صریح مدیر را اجرا کنید.');
  }
  validateWasteSheetPair_(reportSheet, archiveSheet, module);
  const reports = wasteReadRows_(reportSheet, module, false);
  const archived = grants.includes('archive') && normalizeRole_(user.role) === 'admin'
    ? wasteReadRows_(archiveSheet, module, true) : [];
  const visible = grants.includes('reports')
    ? reports
    : reports.filter(record => record.owner === String(user.username));
  return {
    apiVersion: 'waste-v1',
    module: { id: module.id, title: module.title, kind: module.kind },
    user: {
      username: String(user.username),
      displayName: String(user.displayName || user.username),
      role: String(user.role || 'user')
    },
    grants,
    base,
    reports: visible.map(clientSafeReport_),
    archived: archived.map(clientSafeReport_),
    stats: wasteModuleStats_(visible)
  };
}

function listModuleRecords(token, moduleId, filters) {
  const user = session_(token);
  const module = wasteModule_(moduleId);
  const grants = wasteModuleGrants_(user, module.id);
  filters = filters && typeof filters === 'object' && !Array.isArray(filters) ? filters : {};
  const allRecords = filters.scope === 'all';
  if (allRecords && !grants.includes('reports')) throw new Error('برای مشاهده سوابق مشترک مجوز گزارش‌ها را ندارید.');
  if (!allRecords && !grants.includes('history')) {
    throw new Error('برای مشاهده سوابق مجوز ندارید.');
  }
  const ss = SpreadsheetApp.getActive();
  const sh = ss && ss.getSheetByName(module.reportSheet);
  const archive = ss && ss.getSheetByName(module.archiveSheet);
  if (!sh || !archive) {
    throw new Error('فضای ذخیره‌سازی این ماژول کامل راه‌اندازی نشده است؛ ابتدا راه‌اندازی صریح مدیر را اجرا کنید.');
  }
  validateWasteSheetPair_(sh, archive, module);
  const records = wasteReadRows_(sh, module, false);
  const scoped = allRecords ? records : records.filter(record => record.owner === String(user.username));
  const keys = ['date', 'shift', 'personCode', 'station', 'machine', 'part', 'product'];
  return scoped.filter(record => keys.every(key => {
    const wanted = String(filters[key] || '').trim();
    return !wanted || String(record[key] || '').toLocaleLowerCase().includes(wanted.toLocaleLowerCase());
  })).map(clientSafeReport_);
}

function wasteNormalizeWeight_(value, label) {
  const number = Number(String(value === undefined || value === null || value === '' ? 0 : value)
    .replace(/[۰-۹]/g, digit => '۰۱۲۳۴۵۶۷۸۹'.indexOf(digit))
    .replace(/[٠-٩]/g, digit => '٠١٢٣٤٥٦٧٨٩'.indexOf(digit))
    .replace(/٫/g, '.'));
  if (!Number.isFinite(number) || number < 0 || number > 1000000000) {
    throw new Error('فیلد «' + label + '» باید وزن عددی نامنفی و معتبر باشد.');
  }
  return Math.round(number * 1000) / 1000;
}

function wasteNormalizeInteger_(value, label, required) {
  if (value === '' || value === null || value === undefined) {
    if (required) throw new Error('فیلد «' + label + '» الزامی است.');
    return '';
  }
  const number = Number(String(value).replace(/[۰-۹]/g, digit => '۰۱۲۳۴۵۶۷۸۹'.indexOf(digit))
    .replace(/[٠-٩]/g, digit => '٠١٢٣٤٥٦٧٨٩'.indexOf(digit)));
  if (!Number.isSafeInteger(number) || number < 0) throw new Error('فیلد «' + label + '» باید عدد صحیح نامنفی باشد.');
  return number;
}

function wasteFindRow_(sh, schema, recordId) {
  if (sh.getLastRow() < 2) return null;
  const ids = sh.getRange(2, schema.index['شناسه رکورد'] + 1, sh.getLastRow() - 1, 1).getDisplayValues();
  for (let index = 0; index < ids.length; index++) {
    if (String(ids[index][0]) === String(recordId)) {
      return { rowNumber: index + 2, values: sh.getRange(index + 2, 1, 1, schema.headers.length).getValues()[0] };
    }
  }
  return null;
}

function saveModuleRecord(token, moduleId, record) {
  const user = session_(token);
  const module = wasteModule_(moduleId);
  const grants = wasteModuleGrants_(user, module.id);
  if (!record || typeof record !== 'object' || Array.isArray(record)) throw new Error('اطلاعات گزارش معتبر نیست.');
  let recordId = String(record.id || '').trim();
  if (recordId ? !(grants.includes('edit-own') || grants.includes('edit-any')) : !grants.includes('entry')) {
    throw new Error('برای این عملیات مجوز ثبت یا ویرایش ندارید.');
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('سامانه هم‌زمان در حال پردازش است؛ کمی بعد دوباره تلاش کنید.');
  try {
    const base = readModuleBaseData_(moduleId);
    const sheets = wasteSyncCauseColumns_(module, base);
    const sh = sheets.report;
    const schema = sheets.reportSchema;
    const clientMutationId = String(record.clientMutationId || '').trim();
    if (clientMutationId && !/^[A-Za-z0-9_-]{8,128}$/.test(clientMutationId)) throw new Error('شناسه درخواست آفلاین معتبر نیست.');
    if (clientMutationId) {
      const mutationTargets = [
        { sheet: sh, schema, archived: false },
        { sheet: sheets.archive, schema: sheets.archiveSchema, archived: true }
      ];
      for (const target of mutationTargets) {
        if (target.schema.index['شناسه درخواست آفلاین'] === undefined || target.sheet.getLastRow() < 2) continue;
        const mutationColumn = target.schema.index['شناسه درخواست آفلاین'] + 1;
        const mutationValues = target.sheet.getRange(2, mutationColumn, target.sheet.getLastRow() - 1, 1).getDisplayValues();
        const priorIndex = mutationValues.findIndex(row => String(row[0]) === clientMutationId);
        if (priorIndex < 0) continue;
        const priorRow = target.sheet.getRange(priorIndex + 2, 1, 1, target.schema.headers.length).getValues()[0];
        const priorId = String(priorRow[target.schema.index['شناسه رکورد']] || '');
        const priorOwner = String(priorRow[target.schema.index['کاربر ثبت‌کننده']] || '');
        if (priorOwner !== String(user.username) && !grants.includes('edit-any')) {
          throw new Error('شناسه درخواست آفلاین متعلق به کاربر دیگری است.');
        }
        if (recordId && priorId !== recordId) {
          throw new Error('شناسه درخواست آفلاین با شناسه گزارش مطابقت ندارد.');
        }
        if (target.archived) {
          return { saved: true, id: priorId, alreadyApplied: true, archived: true,
            totalWeight: Number(priorRow[target.schema.index['جمع وزن (گرم)']]) || 0,
            quantity: Number(priorRow[target.schema.index['تعداد ضایعات']]) || 0 };
        }
        // Reuse the server ID for an uncertain create, and do not short-circuit
        // edits that retain this mutation key: offline edits must apply their newest
        // payload rather than being mistaken for a completed create replay.
        if (!recordId) recordId = priorId;
        else if (recordId !== priorId) throw new Error('شناسه درخواست آفلاین با شناسه گزارش مطابقت ندارد.');
        break;
      }
    }
    let old = null;
    if (recordId) {
      const found = wasteFindRow_(sh, schema, recordId);
      if (!found) throw new Error('گزارش موردنظر در همین ماژول پیدا نشد.');
      old = found;
      const owner = String(old.values[schema.index['کاربر ثبت‌کننده']] || '');
      if (owner !== String(user.username) && !grants.includes('edit-any')) {
        throw new Error('فقط صاحب گزارش یا کاربر دارای مجوز ویرایش همه گزارش‌ها مجاز است.');
      }
      if (old.values[schema.index['زمان حذف']]) throw new Error('گزارش بایگانی‌شده قابل ویرایش نیست.');
    }
    const date = String(record.date || '').trim().replace(/[۰-۹]/g, digit => '۰۱۲۳۴۵۶۷۸۹'.indexOf(digit))
      .replace(/[٠-٩]/g, digit => '٠١٢٣٤٥٦٧٨٩'.indexOf(digit)).replace(/-/g, '/');
    if (!/^\d{4}\/\d{2}\/\d{2}$/.test(date)) throw new Error('تاریخ شمسی معتبر را وارد کنید.');
    const dateISO = jalaliToIso_(date);
    const shift = String(record.shift || '').trim();
    const operatorCode = String(record.personCode || '').trim().replace(/[۰-۹]/g, digit => '۰۱۲۳۴۵۶۷۸۹'.indexOf(digit))
      .replace(/[٠-٩]/g, digit => '٠١٢٣٤٥٦٧٨٩'.indexOf(digit));
    const operator = (base.operators || []).find(item => String(item.code).trim().replace(/[۰-۹]/g, digit => '۰۱۲۳۴۵۶۷۸۹'.indexOf(digit)) === operatorCode);
    const station = String(record.station || '').trim();
    const product = String(record.product || '').trim();
    const part = String(record.part || '').trim();
    const shifts = (base.shifts || []).map(item => String(item.title || '').trim());
    const stations = base.stations || [], parts = base.parts || [];
    const products = (base.products || []).map(item => String(item.title || '').trim());
    if (!shifts.includes(shift)) throw new Error('شیفت انتخاب‌شده در اطلاعات پایه مشترک وجود ندارد.');
    if (!operator) throw new Error('کد اپراتور در فهرست اپراتورهای مشترک پیدا نشد.');
    if (!stations.includes(station)) throw new Error('ایستگاه انتخاب‌شده در اطلاعات پایه ضایعات وجود ندارد.');
    if (!products.includes(product)) throw new Error('محصول انتخاب‌شده در اطلاعات پایه مشترک وجود ندارد.');
    if (part && !parts.includes(part)) throw new Error('قطعه / شبکه انتخاب‌شده در اطلاعات پایه ضایعات وجود ندارد.');
    const machine = String(record.machine || '').trim();
    if (machine.length > 100) throw new Error('کد دستگاه بیش از حد مجاز طولانی است.');
    if (machine && !(base.machines || []).includes(machine)) throw new Error('کد دستگاه در فهرست اختصاصی این ماژول وجود ندارد.');
    const quantity = wasteNormalizeInteger_(record.quantity, 'تعداد ضایعات', true);
    const incoming = record.weights && typeof record.weights === 'object' && !Array.isArray(record.weights)
      ? record.weights : {};
    const allowedCauses = base.causes || [];
    Object.keys(incoming).forEach(name => {
      if (!allowedCauses.includes(name)) throw new Error('علت ضایعات «' + name + '» در فهرست مشترک فعال نیست.');
    });
    const weights = {};
    allowedCauses.forEach(name => {
      weights[name] = wasteNormalizeWeight_(incoming[name] === undefined ? 0 : incoming[name], 'وزن ' + name);
    });
    if (!allowedCauses.length) throw new Error('ابتدا حداقل یک علت ضایعات را در اطلاعات پایه تعریف کنید.');
    const id = recordId || Utilities.getUuid();
    const now = new Date();
    const row = new Array(schema.headers.length).fill('');
    const set = (name, value) => { if (schema.index[name] !== undefined) row[schema.index[name]] = value; };
    set('شناسه رکورد', id);
    set('کاربر ثبت‌کننده', old ? old.values[schema.index['کاربر ثبت‌کننده']] : user.username);
    set('تاریخ شمسی', date);
    set('تاریخ میلادی ISO', dateISO);
    set('شیفت کاری', shift);
    set('کد اپراتور', operatorCode);
    set('نام اپراتور', String(operator.title || ''));
    set('ایستگاه', station);
    set('کد دستگاه', machine);
    set('قطعه / شبکه', part);
    set('محصول', product);
    set('تعداد ضایعات', quantity);
    set('توضیحات', String(record.notes || '').trim().slice(0, 2000));
    set('زمان ثبت', old ? old.values[schema.index['زمان ثبت']] : now);
    set('آخرین ویرایش', now);
    set('زمان حذف', '');
    set('شناسه درخواست آفلاین', clientMutationId);
    let totalWeight = 0;
    schema.dynamic.forEach(name => {
      const value = weights[name] !== undefined
        ? weights[name]
        : (old ? Math.max(0, Number(old.values[schema.index[name]]) || 0) : 0);
      set(name, value);
      totalWeight += value;
    });
    set('جمع وزن (گرم)', totalWeight);
    if (old) sh.getRange(old.rowNumber, 1, 1, schema.headers.length).setValues([row]);
    else sh.getRange(sh.getLastRow() + 1, 1, 1, schema.headers.length).setValues([row]);
    return { saved: true, id, totalWeight, quantity };
  } finally {
    lock.releaseLock();
  }
}

function deleteModuleRecord(token, moduleId, recordId) {
  const user = session_(token);
  const module = wasteModule_(moduleId);
  const grants = wasteModuleGrants_(user, module.id);
  if (!(grants.includes('edit-own') || grants.includes('edit-any'))) throw new Error('برای انتقال گزارش به بایگانی مجوز ویرایش ندارید.');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('سامانه هم‌زمان در حال پردازش است؛ کمی بعد دوباره تلاش کنید.');
  try {
    const ss = SpreadsheetApp.getActive();
    const report = ss.getSheetByName(module.reportSheet);
    const archive = ss.getSheetByName(module.archiveSheet);
    const pair = validateWasteSheetPair_(report, archive, module);
    const schema = pair.reportSchema;
    const archiveSchema = pair.archiveSchema;
    const found = wasteFindRow_(report, schema, recordId);
    if (!found) {
      const alreadyArchived = wasteFindRow_(archive, archiveSchema, recordId);
      if (alreadyArchived) {
        const archivedOwner = String(alreadyArchived.values[archiveSchema.index['کاربر ثبت‌کننده']] || '');
        if (archivedOwner !== String(user.username) && !grants.includes('edit-any')) {
          throw new Error('فقط صاحب گزارش یا مدیر دارای مجوز مجاز است.');
        }
        return { archived: true, alreadyArchived: true, id: String(recordId) };
      }
      throw new Error('گزارش در سوابق فعال همین ماژول پیدا نشد.');
    }
    const owner = String(found.values[schema.index['کاربر ثبت‌کننده']] || '');
    if (owner !== String(user.username) && !grants.includes('edit-any')) throw new Error('فقط صاحب گزارش یا مدیر دارای مجوز مجاز است.');
    const archived = new Array(archiveSchema.headers.length).fill('');
    archiveSchema.headers.forEach((name, index) => {
      if (schema.index[name] !== undefined) archived[index] = found.values[schema.index[name]];
    });
    if (archiveSchema.index['زمان حذف'] !== undefined) archived[archiveSchema.index['زمان حذف']] = new Date();
    const archiveRow = archive.getLastRow() + 1;
    archive.getRange(archiveRow, 1, 1, archiveSchema.headers.length).setValues([archived]);
    try {
      report.deleteRow(found.rowNumber);
    } catch (error) {
      archive.deleteRow(archiveRow);
      throw error;
    }
    return { archived: true, id: String(recordId) };
  } finally {
    lock.releaseLock();
  }
}

function restoreModuleRecord(token, moduleId, recordId) {
  const user = session_(token);
  const module = wasteModule_(moduleId);
  const grants = wasteModuleGrants_(user, module.id);
  if (normalizeRole_(user.role) !== 'admin' || !grants.includes('archive')) {
    throw new Error('فقط مدیر دارای مجوز بایگانی می‌تواند گزارش را بازیابی کند.');
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('سامانه هم‌زمان در حال پردازش است؛ کمی بعد دوباره تلاش کنید.');
  try {
    const ss = SpreadsheetApp.getActive();
    const report = ss.getSheetByName(module.reportSheet);
    const archive = ss.getSheetByName(module.archiveSheet);
    const pair = validateWasteSheetPair_(report, archive, module);
    const reportSchema = pair.reportSchema;
    const archiveSchema = pair.archiveSchema;
    const found = wasteFindRow_(archive, archiveSchema, recordId);
    if (!found) throw new Error('گزارش بایگانی‌شده پیدا نشد.');
    if (wasteFindRow_(report, reportSchema, recordId)) throw new Error('شناسه گزارش هم‌اکنون در سوابق فعال وجود دارد.');
    const restored = new Array(reportSchema.headers.length).fill('');
    reportSchema.headers.forEach((name, index) => {
      if (archiveSchema.index[name] !== undefined) restored[index] = found.values[archiveSchema.index[name]];
    });
    if (reportSchema.index['زمان حذف'] !== undefined) restored[reportSchema.index['زمان حذف']] = '';
    const reportRow = report.getLastRow() + 1;
    report.getRange(reportRow, 1, 1, reportSchema.headers.length).setValues([restored]);
    try {
      archive.deleteRow(found.rowNumber);
    } catch (error) {
      report.deleteRow(reportRow);
      throw error;
    }
    return { restored: true, id: String(recordId) };
  } finally {
    lock.releaseLock();
  }
}
