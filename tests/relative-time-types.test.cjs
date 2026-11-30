const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');
test('RelativeTime keeps time semantics and formatter-owned content', () => {
  assertTypeFixture([path.resolve(__dirname, 'fixtures/relative-time-types.tsx')]);
});
