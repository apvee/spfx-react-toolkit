const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');
test('Stage contracts bound presentation, state ownership, native attributes and refs', () => {
  assertTypeFixture([
    path.resolve(__dirname, 'fixtures/stage-types.tsx'),
    path.resolve(__dirname, '../packages/spfx-react-toolkit/src/localization/native-resources.internal.d.ts'),
  ]);
});
