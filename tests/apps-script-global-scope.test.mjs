import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';

const root = process.cwd();
const appsScriptRoot = path.join(root, 'apps-script');

function collectGsFiles(directory) {
  return fs.readdirSync(directory, { withFileTypes: true }).flatMap(entry => {
    const fullPath = path.join(directory, entry.name);
    if (entry.isDirectory()) return collectGsFiles(fullPath);
    return entry.isFile() && entry.name.endsWith('.gs') ? [fullPath] : [];
  }).sort();
}

test('all Apps Script files compile together in one project-wide global scope', () => {
  const files = collectGsFiles(appsScriptRoot);
  assert.ok(files.length > 0, 'expected Apps Script source files');
  const source = files.map(file => `// FILE: ${path.relative(root, file)}\n${fs.readFileSync(file, 'utf8')}`).join('\n');
  assert.doesNotThrow(() => new vm.Script(source, { filename: 'apps-script-project.gs' }));
});

test('combined Apps Script source exactly matches the maintained source files', () => {
  const expected = [
    fs.readFileSync(path.join(appsScriptRoot, 'Code.gs'), 'utf8'),
    fs.readFileSync(path.join(appsScriptRoot, 'ModuleService.gs'), 'utf8'),
    fs.readFileSync(path.join(appsScriptRoot, 'ModulePreflight.gs'), 'utf8')
  ].join('\n');
  const actual = fs.readFileSync(path.join(appsScriptRoot, 'Code.gs.complete'), 'utf8');
  assert.equal(actual, expected);
});

test('module configuration uses one namespaced global and migration guards duplicate usernames', () => {
  const service = fs.readFileSync(path.join(appsScriptRoot, 'ModuleService.gs'), 'utf8');
  const preflight = fs.readFileSync(path.join(appsScriptRoot, 'ModulePreflight.gs'), 'utf8');
  assert.equal((service.match(/^const MODULE_CONFIG_\s*=/gm) || []).length, 1);
  assert.doesNotMatch(service, /^const MODULE_(?:PERMISSION_|BASE_)/m);
  assert.match(service, /seenUsernames\.has\(key\)/);
  assert.match(preflight, /unique-usernames/);
  assert.match(preflight, /module-permission-sheet/);
});
