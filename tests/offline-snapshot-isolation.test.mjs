import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import vm from 'node:vm';
import { webcrypto } from 'node:crypto';
import { TextEncoder } from 'node:util';

function createIndexedDB() {
  const stores = new Map();
  const db = {
    objectStoreNames: { contains: name => stores.has(name) },
    createObjectStore(name) { stores.set(name, new Map()); },
    transaction(name) {
      const store = stores.get(name);
      if (!store) throw new Error('Missing object store: ' + name);
      return {
        objectStore() {
          return {
            put(value, key) {
              const request = {};
              queueMicrotask(() => {
                store.set(key, structuredClone(value));
                request.result = key;
                request.onsuccess?.();
              });
              return request;
            },
            get(key) {
              const request = {};
              queueMicrotask(() => {
                request.result = structuredClone(store.get(key));
                request.onsuccess?.();
              });
              return request;
            },
            getAll() {
              const request = {};
              queueMicrotask(() => {
                request.result = [...store.values()].map(value => structuredClone(value));
                request.onsuccess?.();
              });
              return request;
            },
            delete(key) {
              const request = {};
              queueMicrotask(() => {
                store.delete(key);
                request.result = undefined;
                request.onsuccess?.();
              });
              return request;
            }
          };
        }
      };
    }
  };
  return {
    set(name, key, value) { stores.get(name).set(key, structuredClone(value)); },
    delete(name, key) { stores.get(name).delete(key); },
    open() {
      const request = {};
      queueMicrotask(() => {
        request.result = db;
        request.onupgradeneeded?.();
        request.onsuccess?.();
      });
      return request;
    }
  };
}

async function createRuntime() {
  const source = fs.readFileSync(new URL('../pwa-runtime.js', import.meta.url), 'utf8');
  const context = {
    indexedDB: createIndexedDB(),
    crypto: webcrypto,
    TextEncoder,
    navigator: { onLine: false },
    document: { getElementById: () => null },
    performance: { now: () => 1 },
    console,
    setTimeout,
    clearTimeout,
    structuredClone,
    queueMicrotask
  };
  context.window = context;
  context.addEventListener = () => {};
  vm.runInNewContext(source, context, { filename: 'pwa-runtime.js' });
  return { pwa: context.PWA, indexedDB: context.indexedDB };
}

test('offline snapshots and pending reports remain isolated between two users', async () => {
  const { pwa } = await createRuntime();
  const sajjad = {
    user: { username: 'sajjad', role: 'inspector', displayName: 'سجاد' },
    base: { inspectors: [] },
    reports: [{ id: 'sajjad-server-row', owner: 'sajjad', inspectedCount: 10, total: 1 }]
  };
  const yousef = {
    user: { username: 'yousef', role: 'inspector', displayName: 'یوسف' },
    base: { inspectors: [] },
    reports: [{ id: 'yousef-server-row', owner: 'yousef', inspectedCount: 20, total: 2 }]
  };

  await pwa.rememberOfflineAccess('sajjad', 'password-a', sajjad);
  await pwa.rememberOfflineAccess('yousef', 'password-b', yousef);

  await assert.rejects(
    pwa.offlineLogin('sajjad', 'incorrect-password'),
    /نام کاربری یا رمز عبور صحیح نیست/
  );

  const sajjadLogin = await pwa.offlineLogin('sajjad', 'password-a');
  assert.equal(sajjadLogin.snapshot.user.username, 'sajjad');
  let sajjadData = await pwa.call('getAppDataV2_20261207');
  assert.deepEqual(sajjadData.reports.map(row => row.id), ['sajjad-server-row']);

  const queued = await pwa.call('saveReport', null, {
    id: 'sajjad-offline-row',
    date: '1405/10/10',
    shift: 'صبح',
    line: '1',
    customer: 'آزمایشی',
    product: 'رادیاتور',
    inspectedCount: 5,
    defects: { leak: 1 },
    operators: {}
  });
  assert.equal(queued.queued, true);

  const yousefLogin = await pwa.offlineLogin('yousef', 'password-b');
  assert.equal(yousefLogin.snapshot.user.username, 'yousef');
  const yousefData = await pwa.call('getAppDataV2_20261207');
  assert.deepEqual(yousefData.reports.map(row => row.id), ['yousef-server-row']);

  await pwa.offlineLogin('sajjad', 'password-a');
  sajjadData = await pwa.call('getAppDataV2_20261207');
  assert.equal(sajjadData.user.username, 'sajjad');
  assert.ok(sajjadData.reports.some(row => row.id === 'sajjad-offline-row'));
  assert.ok(!sajjadData.reports.some(row => row.id === 'yousef-server-row'));
});

test('legacy shared snapshot is migrated only for the matching username', async () => {
  const { pwa, indexedDB } = await createRuntime();
  const userA = { user: { username: 'user-a', role: 'inspector' }, base: {}, reports: [] };
  const userB = { user: { username: 'user-b', role: 'inspector' }, base: {}, reports: [] };

  await pwa.rememberOfflineAccess('user-a', 'password-a', userA);
  await pwa.rememberOfflineAccess('user-b', 'password-b', userB);

  indexedDB.delete('meta', 'snapshot::user-a');
  indexedDB.delete('meta', 'snapshot::user-b');
  indexedDB.set('meta', 'snapshot', userA);

  assert.equal((await pwa.offlineLogin('user-a', 'password-a')).snapshot.user.username, 'user-a');
  await assert.rejects(
    pwa.offlineLogin('user-b', 'password-b'),
    /نسخه محلی اطلاعات این کاربر موجود نیست/
  );
});
