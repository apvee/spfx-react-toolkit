const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');

test('AutoSkeleton exposes native div contract and essential flat scan props', () => {
  assertTypeFixture([path.resolve(__dirname, 'fixtures/auto-skeleton-types.tsx')]);
});
