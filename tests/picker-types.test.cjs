const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');
test('picker contracts preserve scoped values and reject unsafe property domains', () => {
  assertTypeFixture([
    path.resolve(__dirname, '../packages/spfx-react-toolkit/src/localization/native-resources.internal.d.ts'),
    path.resolve(__dirname, 'fixtures/picker-types.tsx'),
    path.resolve(__dirname, 'fixtures/property-pane-picker-types.ts'),
  ]);
});
