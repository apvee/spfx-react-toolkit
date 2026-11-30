const test = require('node:test');
const { assertControlManifest, assertPackedControl } = require('./fixtures/control-package.helpers.cjs');

const control = 'pagination';

test('Pagination has one explicit canonical alias without public implementation paths', () => {
  assertControlManifest({ control, name: 'Pagination' });
});

test('packed Pagination declarations resolve canonical exports and discriminated pagination props', () => {
  assertPackedControl({
    control,
    privatePaths: [
      '/controls/pagination/pagination',
      '/controls/pagination/pagination-context.internal',
      '/lib/controls/pagination',
    ],
    fixturePath: 'tests/fixtures/pagination-package-consumer.tsx',
    aliasFamilies: [
      ['rootPagination', 'domainPagination', 'controlPagination'],
      ['RootProps', 'DomainProps', 'ControlProps'],
    ],
  });
});
