import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';

const registry = JSON.parse(await readFile(new URL('../modules/registry.json', import.meta.url), 'utf8'));
const allowedKinds = new Set(['inspection', 'waste']);
const allowedCapabilities = new Set(['entry', 'history', 'reports', 'base-data']);
const duplicates = values => values.filter((value, index) => values.indexOf(value) !== index);

test('registry has a supported schema and at least one module', () => {
  assert.equal(registry.schemaVersion, 1);
  assert.ok(Array.isArray(registry.modules) && registry.modules.length > 0);
});
test('module identifiers, slugs and data namespaces are unique', () => {
  for (const key of ['id', 'slug', 'dataNamespace']) {
    const repeated = duplicates(registry.modules.map(module => module[key]));
    assert.deepEqual(repeated, [], `duplicate ${key}: ${repeated.join(', ')}`);
  }
});
test('each module has valid identity, kind, template and capabilities', () => {
  for (const module of registry.modules) {
    assert.match(module.id, /^[a-z][a-z0-9-]*$/);
    assert.match(module.slug, /^[a-z][a-z0-9-]*$/);
    assert.match(module.dataNamespace, /^[a-z][a-z0-9_]*$/);
    assert.ok(module.title?.trim());
    assert.ok(module.templateId?.trim());
    assert.ok(allowedKinds.has(module.kind));
    assert.equal(typeof module.enabled, 'boolean');
    assert.ok(Number.isInteger(module.sortOrder));
    assert.ok(Array.isArray(module.capabilities));
    for (const capability of module.capabilities) assert.ok(allowedCapabilities.has(capability));
  }
});
test('default module exists and is enabled', () => {
  const selected = registry.modules.find(module => module.id === registry.defaultModuleId);
  assert.ok(selected);
  assert.equal(selected.enabled, true);
});
test('waste modules share a template but have isolated data namespaces', () => {
  const waste = registry.modules.filter(module => module.kind === 'waste');
  assert.ok(waste.length >= 2);
  assert.equal(new Set(waste.map(module => module.templateId)).size, 1);
  assert.equal(new Set(waste.map(module => module.dataNamespace)).size, waste.length);
});
test('module sort order is deterministic', () => {
  const orders = registry.modules.map(module => module.sortOrder);
  assert.deepEqual(orders, [...orders].sort((a, b) => a - b));
});
