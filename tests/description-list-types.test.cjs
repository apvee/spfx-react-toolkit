const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');
test('DescriptionList exposes precise native refs, Fluent slots and mutually exclusive content', () => {
  assertTypeFixture([path.resolve(__dirname, 'fixtures/description-list-types.tsx')]);
});
