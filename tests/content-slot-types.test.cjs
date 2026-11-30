const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');
test('content slots preserve shorthand and bounded safe Fluent object contracts', () => {
  assertTypeFixture([path.resolve(__dirname, 'fixtures/content-slot-types.tsx')]);
});
