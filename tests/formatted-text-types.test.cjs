const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');

test('FormattedText accepts native props and independent semantics without legacy typography flags', () => {
  const fixture = path.resolve(__dirname, 'fixtures/formatted-text-types.tsx');
  assertTypeFixture([fixture]);
});
