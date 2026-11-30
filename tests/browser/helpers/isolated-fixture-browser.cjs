const assert = require('node:assert/strict');
const path = require('node:path');
const { withBrowserCleanup } = require('./browser-runtime.cjs');
const { startFixtureServer } = require('./fixture-server.cjs');

async function verifyIsolatedFixture({ root, boundary, chromium, viewport }, run) {
  return withBrowserCleanup(async defer => {
    const directory = path.join(root, 'temp', boundary === 'source' ? 'sx-browser' : 'styles-panel-browser');
    const server = await startFixtureServer({
      directory,
      files: { '/': 'index.html', '/fixture.js': 'fixture.js', '/fixture.js.map': 'fixture.js.map' },
    });
    defer(() => server.close());

    const browser = await chromium.launch({
      headless: true,
      executablePath: process.env.CHROME_EXECUTABLE_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
    });
    defer(() => browser.close());
    const page = await browser.newPage({ viewport });
    const checks = [];
    const errors = [];
    const warnings = [];
    page.on('pageerror', error => errors.push(error.message));
    page.on('console', message => {
      if (message.type() === 'error') errors.push(message.text());
      if (message.type() === 'warning') warnings.push(message.text());
    });

    const check = (name, value, expected) => {
      assert.deepEqual(value, expected, name);
      checks.push(name);
    };
    const details = await run({ page, url: server.url, check });
    check('console errors', errors, []);
    check('console warnings', warnings, []);
    return { boundary, url: server.url, checks, errors, warnings, browser: browser.version(), ...details };
  });
}

module.exports = { verifyIsolatedFixture };
