const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');
test('DataGrid has strict typed and explicit dynamic column and root contracts', () => {
  assertTypeFixture([
    path.resolve(__dirname, 'fixtures/data-grid-types.tsx'),
    path.resolve(__dirname, '../packages/spfx-react-toolkit/src/localization/native-resources.internal.d.ts'),
  ]);
});
