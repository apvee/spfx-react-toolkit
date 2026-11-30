const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');
test('file folder picker types enforce state, source and exact JSON property domains', () => {
  assertTypeFixture([
    path.resolve(__dirname, '../packages/spfx-react-toolkit/src/localization/native-resources.internal.d.ts'),
    path.resolve(__dirname, 'fixtures/file-folder-picker-types.tsx'),
  ]);
});
