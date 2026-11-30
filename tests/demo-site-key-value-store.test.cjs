const assert = require('node:assert/strict');
const { test } = require('node:test');
const { registerStoreDemoCases } = require('./fixtures/executable-examples/store-demo-cases.cjs');
const { createStoreFixture, response, schema } = require('./fixtures/executable-examples/stores-harness.cjs');
const key = 'spfx-toolkit-site-demo-disposable';
const row = (value = '"persisted-value"', id = 12, title = key, description = 'saved metadata') => ({ Id: id, Title: title, Value: value, Description: description, '@odata.etag': '"3"' });
function protocol(rows = [], override = () => undefined) { return r => override(r) ?? (r.url.endsWith('/effectiveBasePermissions') ? response({ High: '0', Low: '14' }) : r.url.includes('/fields?') ? response({ value: schema }) : r.url.includes('/items?') ? response({ value: rows }) : response({})); }
async function active(t, options) { const f = createStoreFixture(t, 'hook', options); f.click('Activate site store'); await f.drain(protocol()); return f; }

registerStoreDemoCases({
  active, protocol, row, key,
  activationLabel: 'Activate site store',
  collectionUrl: f => f.instance.context.pageContext.site.absoluteUrl,
  listTitle: 'SiteKeyValueStore',
  recordsLabel: 'First ten site records',
  payloadLabel: 'Full site payload',
});

test('root/subsite, selected key/value/type and complete current records are readable with full collapsed diagnostics', async t => {
  const f = await active(t); f.instance.context.pageContext.web.absoluteUrl += '/sub'; f.render();
  assert.equal(f.find('Activate site store').disabled, false); f.click('Activate site store'); await f.drain(protocol());
  f.click('Run'); await f.drain(protocol([row()]));
  assert.equal(f.dt('Selected key'), key); assert.equal(f.dt('Selected value'), '"persisted-value"'); assert.equal(f.dt('Value type'), 'string');
  assert.match(f.dt('Current web URL'), /\/sub$/); assert.ok(!f.dt('Collection root URL').endsWith('/sub'));
  assert.ok(f.calls.every(r => !r.url.includes('/sub/_api/')));
  const configuration = f.container.querySelector('[data-demo-configuration]'); assert.ok(configuration.querySelector('input'));
  const commands = [...configuration.querySelectorAll('[role="group"]')].find(n => n.getAttribute('aria-label')?.endsWith(' commands'));
  assert.equal(commands.querySelectorAll('input').length, 0); assert.equal(commands.textContent, 'Run');
  assert.ok(configuration.querySelector('[data-demo-result]')); assert.ok([...configuration.querySelectorAll('button')].some(n => n.textContent === 'Advanced diagnostics' && n.getAttribute('aria-expanded') === 'false'));
});
test('unmount suppresses pending result and permission refresh without React warnings', async t => {
  const f = await active(t); f.click('Run'); const old = f.calls.at(-1); f.unmount(); const before = f.calls.length;
  const errors = t.mock.method(console, 'error', () => {}); await f.flush(() => old.resolve(response({}, 403)));
  assert.equal(f.calls.length, before); assert.equal(errors.mock.callCount(), 0);
});
