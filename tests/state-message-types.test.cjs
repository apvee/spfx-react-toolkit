const test = require('node:test');
const path = require('node:path');
const { assertTypeFixture } = require('./fixtures/assert-type-fixture.cjs');
test('StateMessage owns content and action semantics while forwarding native element types', () => {
  assertTypeFixture([path.resolve(__dirname,'fixtures/state-message-types.tsx')]);
});
