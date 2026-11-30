const assert = require('node:assert/strict');

function assertDemoCardRegions(source) {
  assert.match(source, /<DemoCard/);
  assert.match(source, /controls=\{/);
  assert.match(source, /diagnostics=\{/);
  assert.doesNotMatch(source, /<(input|select|textarea|button|details)\b/);
}

module.exports = { assertDemoCardRegions };
