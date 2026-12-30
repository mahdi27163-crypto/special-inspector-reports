import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';

const read = path => readFile(new URL(path, import.meta.url), 'utf8');

test('login user list does not race a live request against a shorter UI timeout', async () => {
  const index = await read('../index.html');
  const runtime = await read('../pwa-runtime.js');
  assert.match(index, /const a=await PWA\.loginUsers\(\);/);
  assert.doesNotMatch(index, /Promise\.race\(\[PWA\.loginUsers\(\)/);
  assert.match(runtime, /setTimeout\(\(\)=>controller\.abort\(\),45000\)/);
  assert.match(runtime, /clearTimeout\(timeoutId\)/);
  assert.match(runtime, /e\.timeout=timedOut/);
});

test('post-provisioning audit is read-only and checks waste schemas and lifecycle', async () => {
  const preflight = await read('../apps-script/ModulePreflight.gs');
  assert.match(preflight, /function moduleStoragePostflight\(\)/);
  assert.match(preflight, /validateWasteSheetPair_\(report, archive/);
  assert.match(preflight, /module-lifecycle-safety/);
  assert.match(preflight, /waste-storage-postflight/);
  assert.match(preflight, /module-permissions-preserved/);
  assert.match(preflight, /readOnly: true/);
  assert.match(preflight, /هیچ شیت، سلول، مجوز یا داده‌ای را ایجاد یا تغییر نمی‌دهد/);
});

test('preflight distinguishes absent storage from valid initialized pairs and rejects partial pairs', async () => {
  const preflight = await read('../apps-script/ModulePreflight.gs');
  assert.match(preflight, /storageState = 'partial-pair'/);
  assert.match(preflight, /storageState = 'initialized'/);
  assert.match(preflight, /const plannedPairsSafe = planned\.every/);
  assert.match(preflight, /item\.storageState === 'not-created' \|\| item\.schemaValid === true/);
});
