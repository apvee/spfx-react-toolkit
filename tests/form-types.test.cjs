const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');

test('Form has two-way input paths, owned Root options and distinct transformed output', () => {
  assertTypeFixture([
    path.resolve(__dirname, '../packages/spfx-react-toolkit/src/localization/native-resources.internal.d.ts'),
    path.resolve(__dirname, 'fixtures/form-types.tsx'),
  ]);
});
