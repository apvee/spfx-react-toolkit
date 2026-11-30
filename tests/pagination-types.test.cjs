const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');

test('Pagination discriminates state and request variants with native navigation props', () => {
  assertTypeFixture([
    path.resolve(__dirname, 'fixtures/pagination-types.tsx'),
    path.resolve(__dirname, '../packages/spfx-react-toolkit/src/localization/native-resources.internal.d.ts'),
  ]);
});
