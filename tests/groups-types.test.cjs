const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');
test('groups expose native refs, precise Fluent expansion and bounded owned content contracts', () => {
  assertTypeFixture([path.resolve(__dirname, 'fixtures/groups-types.tsx')]);
});
