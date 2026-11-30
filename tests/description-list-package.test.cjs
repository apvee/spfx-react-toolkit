const test = require('node:test');
const assert = require('node:assert/strict');
const { assertControlManifest, assertPackedControl } = require('./fixtures/control-package.helpers.cjs');

const control = 'description-list';

test('DescriptionList import aliases share zero-growth budgets and unrelated consumers exclude the control', () => {
  const contract = require('./fixtures/tree-shaking/contract.json');
  const { checkFixture } = require('../scripts/verification/bundle-contract.internal.cjs');
  const fixture = contract.fixtures.find(item => item.id === 'description-list');
  assert.ok(fixture);
  assert.deepEqual(Object.keys(fixture.variants), ['root', 'domain', 'control']);
  for (const alias of ['root', 'domain']) {
    const comparison = contract.comparisons.find(item => item.candidate === `description-list/${alias}`);
    assert.equal(comparison.reference, 'description-list/control');
    assert.equal(comparison.maxIncreaseBytes, 0);
  }
  for (const group of ['pnp', 'form', 'data-grid', 'shell', 'stage', 'pagination', 'markdown']) {
    assert.ok(fixture.forbiddenModuleGroups.includes(group), group);
  }
  for (const other of contract.fixtures.filter(item => item !== fixture)) {
    assert.ok(other.forbiddenModuleGroups.includes('description-list'), other.id);
    assert.ok(checkFixture({ id: `${other.id}/root`, initialChunkIds: [1], emittedModules: [{
      resource: '@apvee/spfx-react-toolkit/lib/controls/description-list/description-list.js',
      chunks: [1],
    }], retentionObservations: [] }, other, contract).some(message => message.includes('forbidden module group')));
  }
});

test('DescriptionList has one explicit canonical alias without public implementation paths', () => {
  assertControlManifest({ control, name: 'DescriptionList' });
});

test('packed DescriptionList declarations resolve canonical exports and mutually exclusive content props', () => {
  assertPackedControl({
    control,
    privatePaths: [
      '/controls/description-list/description-list',
      '/controls/description-list/description-list-context.internal',
      '/lib/controls/description-list',
    ],
    fixturePath: 'tests/fixtures/description-list-package-consumer.tsx',
    aliasFamilies: [
      ['rootDescriptionList', 'domainDescriptionList', 'controlDescriptionList'],
      ['RootProps', 'DomainProps', 'ControlProps'],
    ],
  });
});
