import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { Script } from 'node:vm';

const readJson = async path => JSON.parse(await readFile(new URL(path, import.meta.url), 'utf8'));
const registry = await readJson('../modules/registry.json');
const inspection = await readJson('../modules/templates/inspection-v1.json');
const waste = await readJson('../modules/templates/waste-v1.json');
const permissions = await readJson('../modules/permission-model.json');
const storage = await readJson('../modules/storage-schema.json');
const api = await readJson('../modules/api-contract.json');
const duplicates = values => values.filter((value, index) => values.indexOf(value) !== index);

test('registry has a supported schema and one central spreadsheet contract', () => {
  assert.equal(registry.schemaVersion, 1);
  assert.equal(registry.storage.spreadsheetMode, 'single');
  assert.equal(registry.storage.usersSheet, 'کاربران');
  assert.equal(registry.storage.sharedBaseDataSheet, 'اطلاعات پایه');
  assert.ok(Array.isArray(registry.modules) && registry.modules.length >= 3);
});

test('module identifiers, slugs, namespaces and report sheets are unique', () => {
  for (const key of ['id', 'slug', 'dataNamespace', 'reportSheet']) {
    const repeated = duplicates(registry.modules.map(module => module[key]));
    assert.deepEqual(repeated, [], `duplicate ${key}: ${repeated.join(', ')}`);
  }
});

test('each module references a valid template and has an explicit lifecycle', () => {
  for (const module of registry.modules) {
    assert.match(module.id, /^[a-z][a-z0-9-]*$/);
    assert.match(module.slug, /^[a-z][a-z0-9-]*$/);
    assert.match(module.dataNamespace, /^[a-z][a-z0-9_]*$/);
    assert.ok(module.title?.trim());
    assert.ok(module.templateId?.trim());
    assert.ok(['inspection-v1', 'waste-v1'].includes(module.templateId));
    assert.ok(['active', 'planned'].includes(module.lifecycle));
    assert.equal(module.enabled, module.lifecycle === 'active');
    assert.equal(module.baseDataSheet, 'اطلاعات پایه');
    assert.ok(Array.isArray(module.capabilities));
  }
});

test('only the existing inspector module is active until waste flows are implemented', () => {
  const active = registry.modules.filter(module => module.enabled);
  assert.deepEqual(active.map(module => module.id), ['special-inspector']);
  assert.ok(registry.modules.filter(module => module.kind === 'waste').every(module => module.lifecycle === 'planned'));
});

test('default module exists and is active', () => {
  const selected = registry.modules.find(module => module.id === registry.defaultModuleId);
  assert.ok(selected);
  assert.equal(selected.enabled, true);
});

test('inspection template preserves the five existing operator groups', () => {
  assert.equal(inspection.id, 'inspection-v1');
  assert.deepEqual(inspection.operatorGroups.map(group => group.label), [
    'کلینج اول',
    'کلینج دوم',
    'ناخنی',
    'تست نشتی خشک/اتک',
    'تست نشتی غوطه‌وری در آب'
  ]);
  for (const id of ['date', 'shift', 'inspectorCode', 'line', 'customer', 'product', 'inspectedCount', 'defects']) {
    assert.ok(inspection.fields.some(field => field.id === id), `missing inspection field: ${id}`);
  }
});

test('both waste modules share the same waste template and isolated report storage', () => {
  const wasteModules = registry.modules.filter(module => module.kind === 'waste');
  assert.equal(wasteModules.length, 2);
  assert.equal(new Set(wasteModules.map(module => module.templateId)).size, 1);
  assert.equal(new Set(wasteModules.map(module => module.dataNamespace)).size, wasteModules.length);
  assert.equal(new Set(wasteModules.map(module => module.reportSheet)).size, wasteModules.length);
  assert.equal(waste.id, 'waste-v1');
  assert.deepEqual(waste.operatorGroups, []);
  for (const id of ['date', 'shift', 'personCode', 'personName', 'station', 'machine', 'part', 'product', 'quantity', 'weights', 'notes']) {
    assert.ok(waste.fields.some(field => field.id === id), `missing waste field: ${id}`);
  }
});

test('waste template keeps causes dynamic and stores their weights in grams', () => {
  const weights = waste.fields.find(field => field.id === 'weights');
  assert.equal(weights.type, 'dynamic-map');
  assert.equal(weights.masterKey, 'causes');
  assert.equal(waste.fields.find(field => field.id === 'quantity').type, 'integer');
});

test('permissions are explicit and system administration is separately protected', () => {
  assert.equal(permissions.schemaVersion, 1);
  assert.deepEqual(permissions.defaultModuleGrants, []);
  assert.ok(permissions.systemAdminOnlyCapabilities.includes('user-management'));
  assert.ok(permissions.moduleCapabilities.includes('entry'));
  assert.ok(permissions.moduleCapabilities.includes('base-data'));
  assert.ok(permissions.moduleCapabilities.includes('dashboard'));
  assert.equal(permissions.migrationPolicy.preserveCurrentModuleId, 'special-inspector');
  assert.equal(permissions.migrationPolicy.newModulesDefaultToNoAccess, true);
  assert.deepEqual(permissions.migrationPolicy.legacyRoleMapping.inspector, ['entry', 'history', 'reports', 'dashboard']);
  assert.ok(permissions.migrationPolicy.note.includes('not infer module access from role'));
  assert.ok(permissions.rules.some(rule => rule.includes('server')));
});

test('module sort order is deterministic', () => {
  const orders = registry.modules.map(module => module.sortOrder);
  assert.deepEqual(orders, [...orders].sort((a, b) => a - b));
});

test('storage schema preserves the eight legacy columns and scopes waste extensions by module', () => {
  const base = storage.sharedSheets.baseData;
  assert.equal(base.name, 'اطلاعات پایه');
  assert.equal(base.extensionStartColumn, 9);
  assert.equal(base.legacyColumns.length, 8);
  assert.deepEqual(base.extensionColumns, ['شناسه ماژول', 'گروه اطلاعات', 'کد', 'عنوان', 'ترتیب', 'فعال']);
  assert.ok(base.migrationRule.includes('Never reorder'));
  assert.equal(base.extensionScope, 'module');
  assert.deepEqual(base.extensionScopeValues, ['waste-aluminum', 'waste-tanks']);
  assert.equal(base.legacySharedScope, 'shared');
  assert.deepEqual(base.extensionGroups, ['stations', 'machines', 'parts', 'causes', 'customers', 'products']);
});

test('each module has a dedicated report and archive sheet in one spreadsheet', () => {
  assert.equal(storage.spreadsheetMode, 'single');
  const sheets = Object.values(storage.modules).flatMap(module => [module.reportSheet, module.archiveSheet]);
  assert.equal(new Set(sheets).size, sheets.length);
  assert.equal(storage.modules['special-inspector'].reportSheet, 'مرجع ثبت');
  assert.equal(storage.modules['special-inspector'].archiveSheet, 'بایگانی');
  for (const id of ['waste-aluminum', 'waste-tanks']) {
    assert.ok(storage.modules[id].fixedColumns.includes('کد اپراتور'));
    assert.equal(storage.modules[id].fixedColumns.some(name => name.includes('علت')), false);
    assert.equal(storage.modules[id].dynamicColumns.source, 'causes');
    assert.equal(storage.modules[id].dynamicColumns.appendOnly, true);
  }
});

test('storage invariants prohibit cross-module record mixing and destructive schema changes', () => {
  assert.ok(storage.invariants.some(rule => rule.includes('own report and archive sheets')));
  assert.ok(storage.invariants.some(rule => rule.includes('moduleId and owner')));
  assert.ok(storage.invariants.some(rule => rule.includes('preserved')));
});

test('module API requires a session and explicit capability checks', () => {
  assert.equal(api.transport.authentication, 'existing-session-token');
  const actions = new Set(api.operations.map(operation => operation.action));
  for (const action of ['getModuleRegistry', 'getModuleAppData', 'listModuleRecords', 'saveModuleRecord', 'deleteModuleRecord', 'getModuleBaseData', 'saveModuleBaseData', 'initializeModuleStorage', 'setUserModulePermissions']) {
    assert.ok(actions.has(action), `missing API operation: ${action}`);
  }
  for (const operation of api.operations) {
    assert.ok(operation.capability);
    assert.ok(Array.isArray(operation.args));
  }
});

test('server security rules reject planned modules and prevent cross-module access', () => {
  assert.ok(api.securityRules.some(rule => rule.includes('disabled or planned')));
  assert.ok(api.securityRules.some(rule => rule.includes('moduleId and recordId')));
  assert.ok(api.securityRules.some(rule => rule.includes('owner from the authenticated session')));
  assert.ok(api.securityRules.some(rule => rule.includes('side effect of login')));
});

test('Google Sheets migration preflight is strictly read-only', async () => {
  const source = await readFile(new URL('../apps-script/ModulePreflight.gs', import.meta.url), 'utf8');
  for (const mutation of ['insertSheet(', 'deleteSheet(', 'deleteRow(', 'appendRow(', '.setValue(', '.setValues(', '.clearContent(', '.clear(']) {
    assert.equal(source.includes(mutation), false, `preflight must not contain mutation: ${mutation}`);
  }
  assert.ok(source.includes('function moduleMigrationPreflight()'));
  assert.ok(source.includes('readOnly: true'));
});

test('existing module permission rows are audited and preserved instead of blocking preflight', async () => {
  const service = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const preflight = await readFile(new URL('../apps-script/ModulePreflight.gs', import.meta.url), 'utf8');
  assert.ok(service.includes('function moduleInspectPermissionRows_('));
  assert.ok(service.includes('alreadyMigrated: true'));
  assert.ok(service.includes('noChanges: true'));
  assert.ok(service.includes("if (audit.state === 'existing-valid')"));
  assert.ok(preflight.includes("permissionAudit.state === 'existing-valid'"));
  assert.ok(preflight.includes('permissionSheetAudit: permissionAudit'));
  assert.ok(preflight.includes('function moduleMigrationPreflight()'));
});

test('permission audit accepts valid existing grants and rejects duplicate or orphan rows', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const sandbox = { CFG: { REPORTS: 'مرجع ثبت', ARCHIVE: 'بایگانی' } };
  new Script(source + '\nglobalThis.__audit = moduleInspectPermissionRows_;', { filename: 'ModuleService permission audit' }).runInNewContext(sandbox);
  const headers = ['نام کاربری', 'شناسه ماژول', 'مجوزها (JSON)', 'فعال', 'به‌روزرسانی‌کننده', 'زمان به‌روزرسانی'];
  const userRows = [['نام کاربری'], ['sajjad']];
  const makeSheet = rows => ({
    getLastRow: () => rows.length,
    getLastColumn: () => Math.max(...rows.map(row => row.length)),
    getRange: (row, col, count, width) => ({
      getDisplayValues: () => rows.slice(row - 1, row - 1 + count).map(item => item.slice(col - 1, col - 1 + width).map(value => value instanceof Date ? value.toISOString() : String(value ?? ''))),
      getValues: () => rows.slice(row - 1, row - 1 + count).map(item => item.slice(col - 1, col - 1 + width))
    })
  });
  const users = makeSheet(userRows);
  const valid = makeSheet([headers, ['sajjad', 'special-inspector', JSON.stringify(['entry', 'history']), true, 'admin', new Date()]]);
  const audit = sandbox.__audit(valid, users);
  assert.equal(audit.ok, true);
  assert.equal(audit.state, 'existing-valid');
  assert.equal(audit.rowCount, 1);
  const duplicate = makeSheet([headers,
    ['sajjad', 'special-inspector', JSON.stringify(['entry']), true, 'admin', new Date()],
    ['SAJJAD', 'special-inspector', JSON.stringify(['history']), true, 'admin', new Date()]
  ]);
  assert.equal(sandbox.__audit(duplicate, users).ok, false);
  const orphan = makeSheet([headers, ['unknown-user', 'special-inspector', JSON.stringify(['entry']), true, 'admin', new Date()]]);
  assert.equal(sandbox.__audit(orphan, users).ok, false);
});

test('Apps Script source files parse as valid JavaScript', async () => {
  for (const path of ['../apps-script/Code.gs', '../apps-script/ModuleService.gs', '../apps-script/ModulePreflight.gs']) {
    const source = await readFile(new URL(path, import.meta.url), 'utf8');
    assert.doesNotThrow(() => new Script(source, { filename: path }), `syntax error in ${path}`);
  }
});

test('module permission service is server-authoritative and migration is admin-only', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  assert.ok(source.includes("normalizeRole_(user.role) !== 'admin'"));
  assert.ok(source.includes('modulePermissionSheet_(false)'));
  assert.ok(source.includes("if (!module.enabled)"));
  assert.ok(source.includes('getAppDataForUser_(user)'));
  assert.ok(source.includes('newModulesRemainDenied: true'));
  assert.ok(source.includes('moduleCapabilitiesForUser_'));
  const appDataStart = source.indexOf('function getModuleAppData(');
  const appDataEnd = source.indexOf('function migrateLegacyModulePermissions(', appDataStart);
  const appDataHandler = source.slice(appDataStart, appDataEnd);
  assert.ok(appDataHandler.includes("selected.id === 'special-inspector'"));
  assert.ok(appDataHandler.includes('getAppDataForUser_(user)'), 'legacy inspector data path must remain intact');
  const functionNames = [...source.matchAll(/function\s+([A-Za-z0-9_$]+)\s*\(/g)].map(match => match[1]);
  assert.equal(new Set(functionNames).size, functionNames.length, 'module service must not contain duplicate function declarations');
});

test('admin UI runs the one-time migration through the authenticated online session', async () => {
  const html = await readFile(new URL('../index.html', import.meta.url), 'utf8');
  assert.ok(html.includes('id="modulePermissionMigrationPanel"'));
  assert.ok(html.includes('onclick="migrateLegacyModulePermissionsUI()"'));
  const start = html.indexOf('async function migrateLegacyModulePermissionsUI()');
  assert.ok(start >= 0);
  const end = html.indexOf('function loadUsers(){', start);
  const handler = html.slice(start, end);
  assert.ok(handler.includes("isAdminRole(data?.user?.role)"));
  assert.ok(handler.includes("!token||!navigator.onLine"));
  assert.ok(handler.includes("confirm("));
  assert.ok(handler.includes("call('migrateLegacyModulePermissions',token)"));
  assert.ok(handler.includes("result.migrated!==true"));
  assert.ok(handler.includes('result.alreadyMigrated'), 'admin UI must report already-migrated grants as a safe no-op');
});
test('Apps Script module registry stays aligned with the declarative registry', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  for (const module of registry.modules) {
    assert.ok(source.includes(`id: '${module.id}'`), `server registry missing ${module.id}`);
    assert.ok(source.includes(`title: '${module.title}'`), `server registry title mismatch for ${module.id}`);
    assert.ok(source.includes(`dataNamespace: '${module.dataNamespace}'`), `server data namespace mismatch for ${module.id}`);
  }
});

test('legacy API dispatch remains backward-compatible when ModuleService is absent', async () => {
  const source = await readFile(new URL('../apps-script/Code.gs', import.meta.url), 'utf8');
  assert.ok(source.includes("if(typeof getModuleRegistry==='function')"));
  assert.ok(source.includes('allowed.getModuleRegistry=getModuleRegistry'));
  assert.ok(source.includes('allowed.migrateLegacyModulePermissions=migrateLegacyModulePermissions'));
});

test('module base-data service reuses legacy lists and isolates waste-specific extensions', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  assert.ok(source.includes('const MODULE_CONFIG_ = Object.freeze({'));
  assert.ok(source.includes('BASE_EXTENSION_START: 9'));
  assert.ok(source.includes('BASE_EXTENSION_HEADERS: Object.freeze('));
  assert.ok(source.includes('readModuleBaseData_'));
  assert.ok(source.includes('saveModuleBaseData'));
  assert.ok(source.includes('MODULE_CONFIG_.BASE_EXTENSION_START'));
  assert.ok(source.includes("BASE_GROUPS: Object.freeze(['stations', 'machines', 'parts', 'causes', 'customers', 'products'])"));
  assert.ok(source.includes("BASE_SHARED_SCOPE: 'shared'"));
  assert.ok(source.includes("BASE_EMPTY_OVERRIDE_CODE: '__empty_override__'"));
  assert.ok(source.includes("BASE_GROUPS: Object.freeze(['stations', 'machines', 'parts', 'causes', 'customers', 'products'])"));
  assert.ok(source.includes("const batchId = '__batch__:' + Utilities.getUuid()"));
  assert.ok(source.includes('const base = readBase_()'));
  assert.ok(source.includes('readModuleBaseData_(moduleId)'));
  assert.ok(source.includes('sharedAcrossWasteModules: false'));
  assert.ok(source.includes('legacySharedFallbackAvailable: true'));
  const saveStart = source.indexOf('function saveModuleBaseData(');
  const saveEnd = source.indexOf('function wasteModuleDefinition_(', saveStart);
  const saveHandler = source.slice(saveStart, saveEnd);
  assert.ok(saveHandler.includes('versionedAppend: true'));
  assert.ok(saveHandler.includes('const batchId ='));
  assert.ok(saveHandler.includes('sh.getRange(appendAt'));
  assert.equal(saveHandler.includes('.clearContent('), false, 'module-specific save must not clear shared or other-module rows');
  assert.equal(saveHandler.includes('setValue(false)'), false, 'module-specific saves must not mutate previous versions');
  assert.equal(source.includes("['shifts', 'people', 'stations', 'parts', 'products', 'causes']"), false);
});


test('waste base-data reads isolate machines and product allow-lists and retain legacy fallback', async () => {
 const source=await readFile(new URL('../apps-script/ModuleService.gs',import.meta.url),'utf8');
 const headers=['شناسه ماژول','گروه اطلاعات','کد','عنوان','ترتیب','فعال'];
 const rows=[
  ['shared','stations','','ایستگاه قدیمی',1,true],
  ['waste-aluminum','stations','','ایستگاه آلومینیوم',1,true],
  ['waste-tanks','stations','','ایستگاه مخازن',1,true],
  ['waste-aluminum','machines','','دستگاه A-01',1,true],
  ['waste-tanks','machines','','دستگاه T-01',1,true],
  ['shared','parts','','قطعه مشترک قدیمی',1,true],
  ['shared','causes','','علت قدیمی',1,true],
  ['waste-aluminum','causes','','علت آلومینیوم',1,true],
  ['waste-aluminum','products','__batch__:alu-old','محصول مخازن',1,true],
  ['waste-aluminum','products','__batch__:alu-v1','محصول آلومینیوم',1,true],
  ['waste-tanks','products','__batch__:tank-v1','محصول مخازن',1,true],
  ['waste-aluminum','customers','__batch__:alu-c1','مشتری آلومینیوم',1,true],
  ['waste-tanks','customers','__batch__:tank-c1','مشتری مخازن',1,true]
 ];
 const sheet={getLastColumn:()=>14,getLastRow:()=>rows.length+1,getRange(row,col,count,width){if(row===1)return{getDisplayValues:()=>[headers.slice(0,width)]};return{getValues:()=>rows.slice(row-2,row-2+count).map(x=>x.slice(0,width))};}};
 const sandbox={CFG:{BASE:'اطلاعات پایه',REPORTS:'مرجع ثبت',ARCHIVE:'بایگانی'},SpreadsheetApp:{getActive:()=>({getSheetByName:()=>sheet})},readBase_:()=>({shifts:[{title:'روز'}],inspectors:[],operators:[{code:'1',title:'اپراتور'}],defects:[],customers:[{title:'مشتری آلومینیوم'},{title:'مشتری مخازن'}],products:[{title:'محصول آلومینیوم'},{title:'محصول مخازن'}]})};
 new Script(source+'\nglobalThis.__readModuleBase=readModuleBaseData_;',{filename:'module base scope regression'}).runInNewContext(sandbox);
 const aluminum=sandbox.__readModuleBase('waste-aluminum'),tanks=sandbox.__readModuleBase('waste-tanks');
 assert.deepEqual(Array.from(aluminum.stations),['ایستگاه آلومینیوم']);
 assert.deepEqual(Array.from(tanks.stations),['ایستگاه مخازن']);
 assert.deepEqual(Array.from(aluminum.machines),['دستگاه A-01']);
 assert.deepEqual(Array.from(tanks.machines),['دستگاه T-01']);
 assert.deepEqual(Array.from(aluminum.parts),['قطعه مشترک قدیمی']);
 assert.deepEqual(Array.from(tanks.parts),['قطعه مشترک قدیمی']);
 assert.deepEqual(Array.from(aluminum.causes),['علت آلومینیوم']);
 assert.deepEqual(Array.from(tanks.causes),['علت قدیمی']);
 assert.deepEqual(Array.from(aluminum.products).map(x=>x.title),['محصول آلومینیوم']);
 assert.deepEqual(Array.from(tanks.products).map(x=>x.title),['محصول مخازن']);
 assert.deepEqual(Array.from(aluminum.customers).map(x=>x.title),['مشتری آلومینیوم']);
 assert.deepEqual(Array.from(tanks.customers).map(x=>x.title),['مشتری مخازن']);
 assert.equal(aluminum.availableProducts.length,2);
});
test('base-data APIs are exposed only when the optional module service is installed', async () => {
  const source = await readFile(new URL('../apps-script/Code.gs', import.meta.url), 'utf8');
  assert.ok(source.includes('allowed.getModuleBaseData=getModuleBaseData'));
  assert.ok(source.includes('allowed.saveModuleBaseData=saveModuleBaseData'));
});

test('combined Apps Script installation file contains all services and parses', async () => {
  const bundle = await readFile(new URL('../apps-script/Code.gs.complete', import.meta.url), 'utf8');
  assert.doesNotThrow(() => new Script(bundle, { filename: 'Code.gs.complete' }));
  for (const marker of ['function doPost(', 'function getModuleRegistry(', 'function saveModuleBaseData(', 'function moduleMigrationPreflight()']) {
    assert.ok(bundle.includes(marker), `combined Apps Script file missing ${marker}`);
  }
  const code = await readFile(new URL('../apps-script/Code.gs', import.meta.url), 'utf8');
  const modules = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const preflight = await readFile(new URL('../apps-script/ModulePreflight.gs', import.meta.url), 'utf8');
  assert.equal(bundle, code + '\n' + modules + '\n' + preflight, 'installation bundle must exactly match the three maintained source files');
});

test('admin can prepare disabled waste storage without enabling user-facing module APIs', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const definitionStart = source.indexOf('function wasteModuleDefinition_(');
  const definitionEnd = source.indexOf('\nfunction ', definitionStart + 10);
  const definition = source.slice(definitionStart, definitionEnd);
  assert.ok(definition.includes("module.kind !== 'waste'"));
  const initStart = source.indexOf('function initializeModuleStorage(');
  const initEnd = source.indexOf('\nfunction ', initStart + 10);
  const init = source.slice(initStart, initEnd);
  assert.ok(init.includes("normalizeRole_(user.role) !== 'admin'"));
  assert.ok(init.includes('wasteModuleDefinition_(moduleId)'));
  assert.equal(init.includes('wasteModule_(moduleId)'), false,
    'provisioning must not depend on enabling the module first');
  const guardedStart = source.indexOf('function wasteModule_(');
  const guardedEnd = source.indexOf('\nfunction ', guardedStart + 10);
  const guarded = source.slice(guardedStart, guardedEnd);
  assert.ok(guarded.includes('if (!module.enabled)'),
    'ordinary waste APIs must still reject disabled modules');
});

test('waste storage schema rejects cause collisions and duplicate headers before provisioning', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const sandbox = { CFG: { REPORTS: 'مرجع ثبت', ARCHIVE: 'بایگانی' } };
  new Script(source + '\nglobalThis.__wasteSchema = { build: wasteBuildHeaders_, validate: validateWasteSheet_, pair: validateWasteSheetPair_ };',
    { filename: 'Waste schema safety' }).runInNewContext(sandbox);
  const helpers = sandbox.__wasteSchema;
  assert.equal(helpers.build(['ترک سطحی']).at(-1), 'ترک سطحی');
  assert.throws(() => helpers.build(['محصول']), /تداخل/);
  assert.throws(() => helpers.build(['ترک', 'ترک']), /تداخل/);
  assert.throws(() => helpers.build(['   ']), /خالی/);
  const makeSheet = (name, headers) => ({
    getName: () => name,
    getLastRow: () => 1,
    getLastColumn: () => headers.length,
    getRange: (row, col, count, width) => ({
      getDisplayValues: () => [headers.slice(col - 1, col - 1 + width).map(String)]
    })
  });
  const fixed = [
    'شناسه رکورد','کاربر ثبت‌کننده','تاریخ شمسی','تاریخ میلادی ISO',
    'شیفت کاری','کد اپراتور','نام اپراتور','ایستگاه','کد دستگاه',
    'قطعه / شبکه','محصول','تعداد ضایعات','جمع وزن (گرم)','توضیحات',
    'زمان ثبت','آخرین ویرایش','زمان حذف','شناسه درخواست آفلاین'
  ];
  assert.throws(() => helpers.validate(makeSheet('گزارش', fixed.concat(['محصول'])), {}), /تداخل/);
  assert.throws(() => helpers.validate(makeSheet('گزارش', fixed.concat(['علت', 'علت'])), {}), /تکراری/);
  const report = makeSheet('گزارش', fixed.concat(['علت الف', 'علت ب']));
  const archiveSameSetDifferentOrder = makeSheet('بایگانی', fixed.concat(['علت ب', 'علت الف']));
  assert.doesNotThrow(() => helpers.pair(report, archiveSameSetDifferentOrder, {}));
  assert.throws(() => helpers.pair(report, makeSheet('بایگانی', fixed.concat(['علت الف'])), {}), /هم‌خوان نیستند/);
});

test('waste schema synchronization preserves historical cause columns in both sheets', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const start = source.indexOf('function wasteSyncCauseColumns_(');
  const end = source.indexOf('\nfunction ', start + 10);
  const fn = source.slice(start, end < 0 ? source.length : end);
  assert.ok(fn.includes('archiveSchema.dynamic.concat(desired)'));
  assert.ok(fn.includes('reportSchema.dynamic.concat(desired)'));
  assert.ok(fn.includes('validateWasteSheetPair_(report, archive, module)'));
  assert.ok(fn.includes('Existing columns and their data are never reordered or deleted.'));
});

test('waste cause synchronization reconciles historical columns without moving or deleting data columns', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const sandbox = {
    CFG: { REPORTS: 'مرجع ثبت', ARCHIVE: 'بایگانی' },
    SpreadsheetApp: { getActive: () => ({ getSheetByName: name => sheets[name] }) }
  };
  const fixed = [
    'شناسه رکورد','کاربر ثبت‌کننده','تاریخ شمسی','تاریخ میلادی ISO',
    'شیفت کاری','کد اپراتور','نام اپراتور','ایستگاه','کد دستگاه',
    'قطعه / شبکه','محصول','تعداد ضایعات','جمع وزن (گرم)','توضیحات',
    'زمان ثبت','آخرین ویرایش','زمان حذف','شناسه درخواست آفلاین'
  ];
  const makeSheet = (name, headers) => ({
    headers: headers.slice(),
    getName: () => name,
    getLastRow: () => 1,
    getLastColumn() { return this.headers.length; },
    getRange(row, col, count, width) {
      return {
        getDisplayValues: () => [this.headers.slice(col - 1, col - 1 + width).map(String)],
        setValues: values => {
          this.headers.splice(col - 1, width, ...values[0]);
        }
      };
    }
  });
  const sheets = {
    گزارش: makeSheet('گزارش', fixed.concat(['علت گزارش'])),
    بایگانی: makeSheet('بایگانی', fixed.concat(['علت بایگانی']))
  };
  new Script(source + '\nglobalThis.__syncCauses = wasteSyncCauseColumns_;',
    { filename: 'Waste cause synchronization' }).runInNewContext(sandbox);
  sandbox.__syncCauses({ reportSheet: 'گزارش', archiveSheet: 'بایگانی' }, { causes: ['علت جدید'] });
  const reportDynamic = sheets.گزارش.headers.slice(fixed.length);
  const archiveDynamic = sheets.بایگانی.headers.slice(fixed.length);
  assert.equal(reportDynamic[0], 'علت گزارش', 'existing report columns must not be reordered');
  assert.equal(archiveDynamic[0], 'علت بایگانی', 'existing archive columns must not be reordered');
  assert.deepEqual([...reportDynamic].sort(), [...archiveDynamic].sort());
  assert.deepEqual([...reportDynamic].sort(), ['علت بایگانی', 'علت جدید', 'علت گزارش'].sort());

  const beforeReport = sheets.گزارش.headers.slice();
  const beforeArchive = sheets.بایگانی.headers.slice();
  assert.throws(() => sandbox.__syncCauses(
    { reportSheet: 'گزارش', archiveSheet: 'بایگانی' }, { causes: ['محصول'] }), /تداخل/);
  assert.deepEqual(sheets.گزارش.headers, beforeReport);
  assert.deepEqual(sheets.بایگانی.headers, beforeArchive);
});

test('waste record services are isolated, permission-gated and never provision sheets during reads', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  for (const name of ['getModuleAppData', 'listModuleRecords', 'saveModuleRecord', 'deleteModuleRecord', 'restoreModuleRecord', 'initializeModuleStorage']) {
    assert.ok(source.includes('function ' + name + '('), 'missing waste service: ' + name);
  }
  assert.ok(source.includes("if (!module.enabled) throw new Error('این ماژول هنوز فعال نشده است.')"));
  const appDataStart = source.indexOf('function getModuleAppData(');
  const appDataEnd = source.indexOf('\\nfunction ', appDataStart + 10);
  const appData = source.slice(appDataStart, appDataEnd < 0 ? source.length : appDataEnd);
  assert.ok(appData.includes("if (!reportSheet || !archiveSheet)"),
    'module reads must fail closed if either required storage sheet is missing');
  assert.ok(appData.includes('فضای ذخیره‌سازی این ماژول کامل راه‌اندازی نشده است'),
    'users must not see an empty report list when module storage was never initialized');
  const listStart = source.indexOf('function listModuleRecords(');
  const listEnd = source.indexOf('\\nfunction ', listStart + 10);
  const listHandler = source.slice(listStart, listEnd < 0 ? source.length : listEnd);
  assert.ok(listHandler.includes("if (!sh || !archive)"),
    'direct history reads must fail closed if either required storage sheet is missing');
  assert.ok(listHandler.includes('validateWasteSheetPair_(sh, archive, module)'),
    'history reads must reject mismatched report/archive schemas before reading records');
  assert.ok(source.includes("filters.scope === 'all'"));
  assert.ok(source.includes("owner !== String(user.username) && !grants.includes('edit-any')"));
  assert.ok(source.includes('wasteSyncCauseColumns_'));
  assert.ok(source.includes('wasteNormalizeWeight_'));
  assert.ok(source.includes('archive.deleteRow(archiveRow)'));
  assert.ok(source.includes('report.deleteRow(reportRow)'));
  assert.ok(source.includes('schema.dynamic.forEach(name => {'));
  assert.ok(source.includes('if (old) sh.getRange(old.rowNumber'));
  const dispatch = await readFile(new URL('../apps-script/Code.gs', import.meta.url), 'utf8');
  for (const action of ['listModuleRecords', 'saveModuleRecord', 'deleteModuleRecord', 'restoreModuleRecord', 'initializeModuleStorage']) {
    assert.ok(dispatch.includes('allowed.' + action + '=' + action), 'bridge missing ' + action);
  }
});

test('waste server replays an active record mutation by applying the newest payload', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const start = source.indexOf('function saveModuleRecord(');
  const end = source.indexOf('\nfunction ', start + 10);
  const fn = source.slice(start, end < 0 ? source.length : end);
  const headers = [
    'شناسه رکورد','کاربر ثبت‌کننده','تاریخ شمسی','تاریخ میلادی ISO','شیفت کاری',
    'کد اپراتور','نام اپراتور','ایستگاه','کد دستگاه','قطعه / شبکه','محصول',
    'تعداد ضایعات','جمع وزن (گرم)','توضیحات','زمان ثبت','آخرین ویرایش',
    'زمان حذف','شناسه درخواست آفلاین','علت'
  ];
  const index = Object.fromEntries(headers.map((name, i) => [name, i]));
  const old = Array(headers.length).fill('');
  old[index['شناسه رکورد']] = 'record-1';
  old[index['کاربر ثبت‌کننده']] = 'sajjad';
  old[index['شناسه درخواست آفلاین']] = 'mutation-12345678';
  old[index['زمان ثبت']] = new Date('2026-12-30T08:00:00Z');
  let written = null;
  const report = {
    getLastRow: () => 2,
    getRange: (row, col, count, width) => ({
      getDisplayValues: () => row === 2 && col === index['شناسه درخواست آفلاین'] + 1 ? [['mutation-12345678']] : [],
      getValues: () => row === 2 && col === 1 ? [old] : [],
      setValues: values => { written = values[0]; }
    })
  };
  const archive = { getLastRow: () => 1 };
  const schema = { headers, dynamic: ['علت'], index };
  const sandbox = {
    session_: () => ({ username: 'sajjad', role: 'user' }),
    wasteModule_: () => ({ id: 'waste-aluminum', reportSheet: 'R', archiveSheet: 'A' }),
    wasteModuleGrants_: () => ['entry', 'edit-own'],
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    readModuleBaseData_: () => ({
      shifts: [{ title: 'صبح' }],
      operators: [{ code: '1', title: 'اپراتور یک' }],
      stations: ['خط یک'], products: [{ title: 'محصول یک' }],
      parts: [], causes: ['علت']
    }),
    wasteSyncCauseColumns_: () => ({ report, archive, reportSchema: schema, archiveSchema: schema }),
    wasteFindRow_: () => ({ rowNumber: 2, values: old }),
    jalaliToIso_: () => '2026-12-30',
    wasteNormalizeInteger_: value => value === '' ? '' : Number(value),
    wasteNormalizeWeight_: value => Number(value),
    Utilities: { getUuid: () => 'new-record-id' }
  };
  const record = {
    id: 'record-1', clientMutationId: 'mutation-12345678',
    date: '1405/10/09', shift: 'صبح', personCode: '1',
    station: 'خط یک', machine: '', part: '', product: 'محصول یک',
    quantity: '2', weights: { علت: '12.5' }, notes: 'اصلاح آفلاین'
  };
  new Script(fn + '\nglobalThis.result = saveModuleRecord("token", "waste-aluminum", globalThis.record);',
    { filename: 'saveModuleRecord replay' }).runInNewContext({ ...sandbox, record });
  assert.equal(written[index['جمع وزن (گرم)']], 12.5);
  assert.equal(written[index['توضیحات']], 'اصلاح آفلاین');
  assert.equal(written[index['شناسه رکورد']], 'record-1');
});

test('waste cause synchronization repairs missing archive columns even when report causes are already current', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const start = source.indexOf('function wasteSyncCauseColumns_(');
  const end = source.indexOf('\\nfunction ', start + 10);
  const fn = source.slice(start, end < 0 ? source.length : end);
  assert.ok(fn.includes('const reportMissing = uniqueMissing(archiveSchema.dynamic.concat(desired), reportSchema.dynamic)'));
  assert.ok(fn.includes('const archiveMissing = uniqueMissing(reportSchema.dynamic.concat(desired), archiveSchema.dynamic)'));
  assert.ok(fn.includes('if (archiveMissing.length)'));
  assert.ok(fn.includes('if (reportMissing.length)'));
  assert.ok(fn.includes('validateWasteSheetPair_(report, archive, module)'));
});

test('offline mutation replay verifies ownership before returning archived replay status', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const start = source.indexOf('function saveModuleRecord(');
  const end = source.indexOf('\\nfunction ', start + 10);
  const fn = source.slice(start, end < 0 ? source.length : end);
  const ownerCheck = fn.indexOf("if (priorOwner !== String(user.username) && !grants.includes('edit-any'))");
  const archivedReturn = fn.indexOf('if (target.archived)');
  assert.ok(ownerCheck >= 0 && ownerCheck < archivedReturn,
    'record ownership must be checked before archived replay can return record metadata');
  assert.ok(fn.includes("if (recordId && priorId !== recordId)"));
});

test('offline replay applies the latest payload when an edit retains its original mutation ID', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const start = source.indexOf('function saveModuleRecord(');
  const end = source.indexOf('\\nfunction ', start + 10);
  const fn = source.slice(start, end < 0 ? source.length : end);
  assert.ok(fn.includes('if (!recordId) recordId = priorId;'));
  assert.ok(fn.includes("else if (recordId !== priorId) throw new Error"));
  const mutationStart = fn.indexOf('if (clientMutationId) {');
  const mutationEnd = fn.indexOf('    let old = null;', mutationStart);
  const replay = fn.slice(mutationStart, mutationEnd);
  assert.ok(replay.includes('if (target.archived)'));
  assert.ok(replay.includes('if (!recordId) recordId = priorId;'));
  assert.equal(replay.includes('alreadyApplied: true, archived: false'), false);
  assert.ok(fn.indexOf('const found = wasteFindRow_') > mutationEnd);
});

test('waste numeric validators accept Persian digits and decimal gram weights but reject invalid values', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const sandbox = {};
  new Script(source + '\nglobalThis.__wasteValidators = { weight: wasteNormalizeWeight_, integer: wasteNormalizeInteger_ };', { filename: 'ModuleService validators' }).runInNewContext(sandbox);
  assert.equal(sandbox.__wasteValidators.weight('۱۲٫۵'), 12.5);
  assert.equal(sandbox.__wasteValidators.weight('١٢.٢٥'), 12.25);
  assert.equal(sandbox.__wasteValidators.integer('۱۲', 'تعداد', true), 12);
  assert.throws(() => sandbox.__wasteValidators.weight('-1', 'وزن'), /وزن/);
  assert.throws(() => sandbox.__wasteValidators.integer('1.5', 'تعداد', true), /عدد صحیح/);
});

test('admin can explicitly configure their own waste-module page grants', async () => {
  const ui = await readFile(new URL('../modules/module-ui.js', import.meta.url), 'utf8');
  assert.equal(ui.includes("u.role==='admin'||tr.querySelector('.module-perm-btn')"), false);
  assert.ok(ui.includes("if(!u||tr.querySelector('.module-perm-btn'))return;"));
  assert.ok(ui.includes("call('setUserModulePermissions',token,permissionUser,moduleId,selected)"));
});

test('waste form normalizes Jalali dates and reuses an idempotency key after uncertain online creates', async () => {
  const ui = await readFile(new URL('../modules/module-ui.js', import.meta.url), 'utf8');
  assert.ok(ui.includes("padStart(2,'0')"));
  assert.ok(ui.includes("pendingMutationId=pendingMutationId||"));
  assert.ok(ui.includes('r.clientMutationId=pendingMutationId'));
  assert.ok(ui.includes("pendingMutationId=''"));
});

test('waste module UI uses the shared shell, explicit grants and guarded online writes', async () => {
  const ui = await readFile(new URL('../modules/module-ui.js', import.meta.url), 'utf8');
  new Script(ui, { filename: 'modules/module-ui.js' });
  assert.ok(ui.includes("call('getModuleRegistry',token)"));
  assert.ok(ui.includes("call('getModuleAppData',token,id)"));
  assert.ok(ui.includes("m.enabled&&m.available"));
  assert.ok(ui.includes("if(!online())"));
  assert.ok(ui.includes("call('saveModuleRecord',token,active,r)"));
  assert.ok(ui.includes("call('listModuleRecords',token,active"));
  assert.ok(ui.includes("call('saveModuleBaseData',token,active"));
  assert.ok(ui.includes("call('restoreModuleRecord',token,active,id)"));
  assert.ok(ui.includes("call('getUserModulePermissions',token,permissionUser)"));
  assert.ok(ui.includes("call('setUserModulePermissions',token,permissionUser,moduleId,selected)"));
  assert.ok(ui.includes("modules.filter(m=>m.enabled&&m.kind==='waste')"), 'waste permission editor must not modify legacy inspector grants');
  assert.ok(ui.includes('attachUserPermissionButtons'));
  assert.ok(ui.includes("saveButton.hidden=!isAdmin()"), 'only administrators should see shared waste base-data editing controls');
  assert.ok(ui.includes('مستقل') || ui.includes('جایگزین مجوزهای قبلی'));
  assert.ok(ui.includes("document.querySelector('.nav')"));
  assert.ok(ui.includes("document.querySelector('.topbar-meta')"));
  const html = await readFile(new URL('../index.html', import.meta.url), 'utf8');
  assert.ok(html.includes('<script src="./modules/module-ui.js"></script>'));
  assert.ok(html.includes('ModuleUI.afterLogin()'));
  const worker = await readFile(new URL('../sw.js', import.meta.url), 'utf8');
  assert.ok(worker.includes("'./modules/module-ui.js'"));
  const workflow = await readFile(new URL('../.github/workflows/build-installers.yml', import.meta.url), 'utf8');
  assert.ok(workflow.includes("'modules/module-ui.js'"));
  assert.ok(workflow.includes('cp modules/module-ui.js native-web/modules/'));
  assert.ok(workflow.includes('Copy-Item modules/module-ui.js native-web/modules/'));
});

test('waste module offline cache and synchronization are user-scoped and retry-safe', async () => {
  const runtime = await readFile(new URL('../pwa-runtime.js', import.meta.url), 'utf8');
  const service = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const ui = await readFile(new URL('../modules/module-ui.js', import.meta.url), 'utf8');
  assert.ok(runtime.includes('DB_VERSION=2'));
  assert.ok(runtime.includes("moduleSnapshots:'moduleSnapshots'"));
  assert.ok(runtime.includes("moduleQueue:'moduleQueue'"));
  assert.ok(runtime.includes('moduleRegistry::'));
  for (const name of ['cacheModuleSnapshot', 'getModuleSnapshot', 'cacheModuleRegistry', 'getModuleRegistry', 'localModuleSave', 'localModuleDelete']) {
    assert.ok(runtime.includes(name), 'missing offline module operation: ' + name);
  }
  assert.ok(runtime.includes("remoteCall('saveModuleRecord',token,item.moduleId,item.payload)"));
  assert.ok(runtime.includes('item.deleteAfterSync'));
  assert.ok(service.includes("'شناسه درخواست آفلاین'"));
  assert.ok(service.includes('clientMutationId'));
  assert.ok(service.includes('priorOwner !== String(user.username)'));
  assert.ok(service.includes("if (target.archived)"));
  assert.ok(service.includes('recordId = priorId'));
  assert.ok(service.includes("/^[A-Za-z0-9_-]{8,128}$/"));
  assert.ok(service.includes('alreadyArchived: true'));
  assert.ok(runtime.includes('existing?._clientMutationId'), 'offline edits to a locally-created record must retain their idempotency key');
  assert.ok(runtime.includes('deleteAfterSync'), 'offline create-then-delete must not orphan a remote create');
  assert.ok(service.includes('شناسه درخواست آفلاین'));
  assert.ok(ui.includes('PWA.localModuleSave(active,r)'));
  assert.ok(ui.includes('PWA.localModuleDelete(active,id)'));
  assert.ok(ui.includes('PWA.getModuleSnapshot(data?.user?.username,id)'));
});

test('waste forms use the existing shared operator and product lists', () => {
  assert.equal(waste.fields.find(field => field.id === 'personCode').masterKey, 'operators');
  assert.deepEqual(waste.masterDataKeys, ['shifts', 'operators', 'customers', 'products', 'stations', 'machines', 'parts', 'causes']);
  assert.equal(waste.masterDataKeys.includes('people'), false);
});


test('waste cause synchronization never requests a zero-width sheet range', async () => {
  const source = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const start = source.indexOf('function wasteSyncCauseColumns_(');
  const end = source.indexOf('\nfunction ', start + 10);
  const fn = source.slice(start, end < 0 ? source.length : end);
  assert.ok(fn.includes('if (reportMissing.length) {'));
  assert.ok(fn.includes('report.getRange(1, reportSchema.headers.length + 1, 1, reportMissing.length)'));
  assert.ok(fn.includes('if (archiveMissing.length)'));
  assert.ok(fn.includes('archive.getRange(1, archiveSchema.headers.length + 1, 1, archiveMissing.length)'));
});

test('all module UI actions are exposed through the authenticated Apps Script bridge', async () => {
  const ui = await readFile(new URL('../modules/module-ui.js', import.meta.url), 'utf8');
  const dispatch = await readFile(new URL('../apps-script/Code.gs', import.meta.url), 'utf8');
  const calls = [...new Set([...ui.matchAll(/call\(['"]([^'"]+)['"]/g)].map(match => match[1]))];
  for (const action of calls) {
    assert.ok(dispatch.includes('allowed.' + action + '=' + action), 'Apps Script bridge missing UI action: ' + action);
  }
});


test('personal waste history remains owner-scoped even when shared reports permission is also granted', async () => {
  const service = await readFile(new URL('../apps-script/ModuleService.gs', import.meta.url), 'utf8');
  const ui = await readFile(new URL('../modules/module-ui.js', import.meta.url), 'utf8');
  const start = service.indexOf('function listModuleRecords(');
  const end = service.indexOf('\\nfunction ', start + 10);
  const handler = service.slice(start, end < 0 ? service.length : end);
  assert.ok(handler.includes("if (allRecords && !grants.includes('reports'))"));
  assert.ok(handler.includes("if (!allRecords && !grants.includes('history'))"));
  assert.ok(handler.includes("const scoped = allRecords ? records : records.filter(record => record.owner === String(user.username))"));
  assert.ok(ui.includes("{scope:reportMode?'all':'mine'}"));
  assert.ok(ui.includes("(state.reports||[]).filter(r=>r.owner===state.user.username)"));
  assert.ok(ui.includes('if(reportMode){state.reports=rows||[];'));
});


test('service worker cache version advances when modular UI assets change', async () => {
  const worker = await readFile(new URL('../sw.js', import.meta.url), 'utf8');
  assert.ok(worker.includes("const CACHE = 'special-inspector-pwa-v220';"));
  assert.ok(worker.includes("'./modules/module-ui.js'"));
});
