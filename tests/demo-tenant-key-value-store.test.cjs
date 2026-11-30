const assert = require('node:assert/strict');
const { test } = require('node:test');
const { registerStoreDemoCases } = require('./fixtures/executable-examples/store-demo-cases.cjs');
const { createStoreFixture, response, schema } = require('./fixtures/executable-examples/stores-harness.cjs');
const key = 'spfx-toolkit-tenant-demo-disposable';
const row = (value = '"persisted-value"', id = 12, title = key, description = 'saved metadata') => ({ Id: id, Title: title, Value: value, Description: description, '@odata.etag': '"3"' });
function protocol(rows = [], override = () => undefined) { return r => override(r) ?? (r.url.endsWith('/_api/SP_TenantSettings_Current') ? response({ CorporateCatalogUrl: 'https://tenant.test/sites/catalog-a' }) : r.url.endsWith('/effectiveBasePermissions') ? response({ High: '0', Low: '14' }) : r.url.includes('/fields?') ? response({ value: schema }) : r.url.includes('/items?') ? response({ value: rows }) : response({})); }
async function active(t, options) { const f = createStoreFixture(t, 'tenantHook', options); f.click('Activate tenant store'); await f.drain(protocol()); return f; }

registerStoreDemoCases({
  active, protocol, row, key,
  activationLabel: 'Activate tenant store',
  collectionUrl: () => 'https://tenant.test/sites/catalog-a',
  listTitle: 'TenantKeyValueStore',
  recordsLabel: 'First ten tenant records',
  payloadLabel: 'Full tenant payload',
});

test('captured logical tenant scope and selected values remain readable with full collapsed diagnostics', async t => {
  const f = await active(t); f.click('Run'); await f.drain(protocol([row()]));
  assert.equal(f.dt('Selected key'), key); assert.equal(f.dt('Selected value'), '"persisted-value"'); assert.equal(f.dt('Value type'), 'string');
  assert.match(f.dt('Discovery web URL'), /clients-one$/); assert.match(f.dt('Collection root URL'), /clients-one$/);
  assert.match(f.container.textContent, /Physical catalog URL is unavailable through this hook/);
  assert.ok(f.calls.filter(r => r.url.includes('TenantKeyValueStore')).every(r => r.url.startsWith('https://tenant.test/sites/catalog-a/')));
  const configuration = f.container.querySelector('[data-demo-configuration]'); assert.ok(configuration.querySelector('input'));
  assert.ok(configuration.querySelector('[data-demo-result]')); assert.ok([...configuration.querySelectorAll('button')].some(n => n.textContent === 'Advanced diagnostics' && n.getAttribute('aria-expanded') === 'false'));
});
test('unmount suppresses pending result and permission refresh without React warnings', async t => {
  const f = await active(t); f.click('Run'); await f.drain(r => r.url.includes('/items?') ? undefined : protocol()(r)); const old = f.calls.at(-1); f.unmount(); const before = f.calls.length;
  const errors = t.mock.method(console, 'error', () => {}); await f.flush(() => old.resolve(response({}, 403)));
  assert.equal(f.calls.length, before); assert.equal(errors.mock.callCount(), 0);
});

for (const kind of ['tenantHook', 'tenantService']) for (const readFails of [false, true]) test(`${kind} numeric recipe separates saved text from ${readFails ? 'failed' : 'successful'} readback`, async t => {
  const f = createStoreFixture(t, kind);
  if (kind === 'tenantHook') { f.click('Activate tenant store'); await f.drain(protocol()); f.change('Operation', 'roundtrip'); }
  else f.change('Catalog URL', 'https://tenant.test/sites/catalog-a');
  f.check('I consent to this exact disposable mutation'); f.click('Save and read numeric-looking text'); let written;
  await f.drain(r => {
    if (r.method === 'POST') { written = JSON.parse(r.init.body); return response({}); }
    if (r.url.includes('/items?') && written) return readFails ? response({}, 403) : response({ value: [row(written.Value)] });
    return protocol()(r);
  });
  assert.equal(written.Value, '"123"');
  assert.equal(written.Description, kind === 'tenantHook' ? 'Application version' : '');
  assert.match(f.container.textContent, /Saved /);
  assert.equal(f.calls.filter(r => r.url.includes('/items?')).length, 2, 'one Save snapshot and one explicit recipe Get');
  if (readFails) { assert.match(f.container.textContent, /Forbidden/); assert.ok(!f.container.textContent.includes('Read back exact')); }
  else { assert.match(f.container.textContent, /Read back exact text 123 \(string\)/); assert.equal(f.dt('Value type'), 'string'); }
});
for (const action of ['save', 'remove']) test(`tenant ${action} HTTP 403 preserves the write failure without successful messaging`, async t => {
  const f = await active(t); f.change('Operation', action); f.check('I consent to this exact disposable mutation'); f.click('Run'); if (action === 'remove') f.click('Confirm removal');
  await f.drain(protocol([row()], r => r.method === 'POST' ? response({}, 403) : undefined));
  assert.match(f.container.textContent, /Forbidden/); assert.ok(!f.container.textContent.includes(action === 'save' ? 'Saved ' : 'Removed '));
});
