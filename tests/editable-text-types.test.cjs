const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');
test('EditableText source types require controlled accessible Edit and exclude owned native content', () => {
  assertTypeFixture([path.resolve(__dirname, 'fixtures/editable-text-types.tsx')]);
});
