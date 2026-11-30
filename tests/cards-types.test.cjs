const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');
test('cards preserve native props and bounded content/media types', () => {
  assertTypeFixture([path.resolve(__dirname, 'fixtures/cards-types.tsx')]);
});
