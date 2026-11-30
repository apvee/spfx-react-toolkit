const test = require('node:test');
const { assertControlManifest, assertPackedControl } = require('./fixtures/control-package.helpers.cjs');

const control = 'stage';

test('Stage has one explicit canonical alias without public implementation paths', () => {
  assertControlManifest({ control, name: 'Stage' });
});

test('packed Stage declarations resolve canonical compound exports and precise presentation props', () => {
  assertPackedControl({
    control,
    privatePaths: [
      '/controls/stage/stage',
      '/controls/stage/stage-context.internal',
      '/lib/controls/stage',
    ],
    fixturePath: 'tests/fixtures/stage-package-consumer.tsx',
    aliasFamilies: [
      ['rootStage', 'domainStage', 'controlStage'],
      ['RootProps', 'DomainProps', 'ControlProps'],
    ],
  });
});
