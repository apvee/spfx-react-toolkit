const assert = require('node:assert/strict');
const { test } = require('node:test');
const { response } = require('./stores-harness.cjs');

// Register the shared observable contracts against each store's actual scenario and protocol.
function registerStoreDemoCases({
  active, protocol, row, key, activationLabel, collectionUrl, listTitle, recordsLabel, payloadLabel,
}) {
  const nextPage = f => `${collectionUrl(f)}/_api/web/lists/getByTitle('${listTitle}')/items?$skiptoken=2`;

  for (const [action, message] of [['get', 'not found'], ['list', 'Loaded 0']]) {
    test(`${action} current HTTP failure never becomes absent/empty on rerender and retry succeeds`, async t => {
      const f = await active(t);
      f.change('Operation', action);
      f.click('Run');
      await f.drain(protocol([], r => r.url.includes('/items?') ? response({}, 403) : undefined));
      assert.match(f.container.textContent, /Forbidden/);
      assert.ok(!f.container.textContent.includes(message));
      f.render();
      assert.ok(!f.container.textContent.includes(message));
      f.click('Run');
      await f.drain(protocol());
      assert.ok(f.container.textContent.includes(message));
      assert.ok(!f.container.textContent.includes('Forbidden'));
    });
  }

  for (const action of ['save', 'remove']) {
    test(`${action} rejects HTTP 412 without success and uses the observed ETag`, async t => {
      const f = await active(t);
      f.change('Operation', action);
      f.check('I consent to this exact disposable mutation');
      f.click('Run');
      if (action === 'remove') f.click('Confirm removal');
      await f.drain(protocol([row()], r => r.method === 'POST' ? response({}, 412) : undefined));
      assert.match(f.container.textContent, /Precondition Failed/);
      assert.ok(!f.container.textContent.includes(action === 'save' ? 'Saved ' : 'Removed '));
      assert.equal(f.calls.find(r => r.method === 'POST').init.headers['If-Match'], '"3"');
    });
  }

  test('list walks actual later pages in order with full count and first-ten readable rows', async t => {
    const f = await active(t);
    f.change('Operation', 'list');
    const next = nextPage(f);
    f.click('Run');
    await f.drain(protocol([], r => {
      if (!r.url.includes('/items?')) return undefined;
      return response(r.url === next ? { value: [row('"last"', 12, 'last')] } : {
        value: Array.from({ length: 11 }, (_, i) => row('"value"', i + 1, 'key-' + i)),
        '@odata.nextLink': next,
      });
    }));
    assert.match(f.container.textContent, /Loaded 12/);
    assert.match(f.container.textContent, /Inventory count: 12/);
    const rows = f.container.querySelector(`[aria-label="${recordsLabel}"]`);
    assert.equal(rows.querySelectorAll('dt').length, 10);
    assert.equal(rows.querySelector('dt').textContent, 'key-0');
    f.click('Advanced diagnostics');
    f.click(payloadLabel);
    assert.ok(f.container.querySelector(`[aria-label="${payloadLabel}"]`).textContent.includes('"last"'));
  });

  test('later paging error never reports partial inventory', async t => {
    const f = await active(t);
    f.change('Operation', 'list');
    const next = nextPage(f);
    f.click('Run');
    await f.drain(protocol([], r => {
      if (!r.url.includes('/items?')) return undefined;
      return r.url === next ? response({}, 403) : response({ value: [row()], 'odata.nextLink': next });
    }));
    assert.match(f.container.textContent, /Forbidden/);
    assert.ok(!f.container.textContent.includes('Loaded '));
    assert.equal(f.container.querySelector(`[aria-label="${recordsLabel}"]`), null);
  });

  test('target edits and collection change invalidate pending read without another business request', async t => {
    const f = await active(t);
    f.click('Run');
    await f.drain(r => r.url.includes('/items?') ? undefined : protocol()(r));
    const old = f.calls.at(-1);
    const count = f.calls.length;
    f.change('Key', 'new-target');
    assert.equal(f.calls.length, count);
    old.settled = true;
    await f.flush(() => old.resolve(response({ value: [row('"obsolete-value"')] })));
    await f.drain(protocol());
    assert.ok(!f.container.textContent.includes('obsolete-value'));
    f.click('Run');
    f.instance.context.pageContext.site.absoluteUrl += '-other';
    f.render();
    await f.drain(protocol([row('"obsolete-other"')]));
    assert.ok(!f.container.textContent.includes('obsolete-other'));
    assert.equal(f.find(activationLabel).disabled, false);
  });

  const formats = [
    ['text', '', ''],
    ['text', '123', '123'],
    ['text', 'true', 'true'],
    ['text', 'null', 'null'],
    ['text', '{"enabled":true}', '{"enabled":true}'],
    ['bigint', '9007199254740993', '9007199254740993'],
    ['date', '2026-01-02T03:04:05Z', '2026-01-02T03:04:05.000Z'],
    ['json', '{"enabled":true}', { enabled: true }],
  ];
  for (const [format, input, expected] of formats) {
    test(`actual ${format} save/read preserves exact ${JSON.stringify(input)}`, async t => {
      const f = await active(t);
      f.change('Operation', 'save');
      f.change('Value format', format);
      f.change('Value', input);
      f.check('I consent to this exact disposable mutation');
      f.click('Run');
      let raw;
      await f.drain(protocol([], r => {
        if (r.method === 'POST') {
          raw = JSON.parse(r.init.body);
          return response({});
        }
      }));
      assert.equal(raw.Title, key);
      f.change('Operation', 'get');
      f.click('Run');
      await f.drain(protocol([row(raw.Value)]));
      assert.equal(f.dt('Selected value'), JSON.stringify(expected) + (expected === '' ? ' (empty string)' : ''));
      assert.equal(f.dt('Value type'), typeof expected);
    });
  }

  test('description omission preserves and explicit empty replacement clears destination metadata', async t => {
    const f = await active(t);
    f.change('Operation', 'save');
    for (const replace of [false, true]) {
      if (replace) {
        f.check('Replace/clear destination description');
        f.change('Description', '');
      }
      f.check('I consent to this exact disposable mutation');
      f.click('Run');
      await f.drain(protocol([row()]));
      assert.equal(
        JSON.parse(f.calls.filter(r => r.method === 'POST').at(-1).init.body).Description,
        replace ? '' : 'saved metadata'
      );
    }
  });

  for (const [format, value] of [['json', '{invalid'], ['bigint', '1.2'], ['date', 'not a date']]) {
    test(`invalid ${format} produces local error before any mutation/setup`, async t => {
      const f = await active(t);
      f.change('Operation', 'save');
      f.change('Value format', format);
      f.change('Value', value);
      f.check('I consent to this exact disposable mutation');
      const count = f.calls.length;
      f.click('Run');
      await f.flush();
      assert.equal(f.calls.length, count);
      assert.ok(f.container.querySelector('[role="alert"]'));
      assert.ok(!f.container.textContent.includes('Saved '));
    });
  }
}

module.exports = { registerStoreDemoCases };
