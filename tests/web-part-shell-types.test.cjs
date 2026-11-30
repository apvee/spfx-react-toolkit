const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');
const ts = require('typescript');
const fs = require('node:fs');

test('generic Shell API preserves instance properties and native ref without alternate title/engine pathways', () => {
  assertTypeFixture([path.resolve(__dirname, 'fixtures/web-part-shell-types.tsx')]);
});

test('metadata is fresh and additive, marks only plain title and has no runtime SPFx imports', () => {
  const source = fs.readFileSync(path.resolve(__dirname, '../packages/spfx-react-toolkit/src/controls/web-part-shell/web-part-shell-metadata.ts'), 'utf8');
  const output = ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.CommonJS } }).outputText;
  const module = { exports: {} }; new Function('module', 'exports', output)(module, module.exports);
  const a = module.exports.getWebPartShellPropertiesMetadata(); const b = module.exports.getWebPartShellPropertiesMetadata();
  assert.deepEqual(a, { title: { isSearchablePlainText: true } }); assert.notEqual(a, b); assert.notEqual(a.title, b.title);
  a.title.isSearchablePlainText = false; assert.equal(b.title.isSearchablePlainText, true);
  const own = { listId: { isLink: true } }; const merged = { ...own, ...b }; assert.equal(merged.listId, own.listId);
  assert.doesNotMatch(output, /require\(|PropertyPane|isHtmlString/);
});
