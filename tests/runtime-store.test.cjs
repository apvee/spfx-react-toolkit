const test = require('node:test');
const assert = require('node:assert/strict');
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

const root = path.resolve(__dirname, '..');

test('compiled runtime store notifies only for changed state and snapshots subscribers', t => {
  const outDir = fs.mkdtempSync(path.join(os.tmpdir(), 'spfx-runtime-store-verify-'));
  t.after(() => fs.rmSync(outDir, { recursive: true, force: true }));

  execFileSync(process.execPath, [
    require.resolve('typescript/bin/tsc'),
    'packages/spfx-react-toolkit/src/core/runtime-store.internal.ts',
    '--module',
    'commonjs',
    '--target',
    'es2020',
    '--skipLibCheck',
    '--esModuleInterop',
    '--outDir',
    outDir,
    '--pretty',
    'false',
  ], { cwd: root, stdio: 'inherit' });

  const { createSPFxRuntimeStore, createDefaultSPFxRuntimeState } = require(path.join(outDir, 'runtime-store.internal.js'));

  const defaultState = createDefaultSPFxRuntimeState();
  assert.deepEqual(defaultState.teams, { supported: false, initialized: false });
  assert.equal(defaultState.theme, undefined);
  assert.equal(defaultState.displayMode, undefined);

  const store = createSPFxRuntimeStore(defaultState);
  assert.deepEqual(store.getState(), defaultState);

  let notifications = 0;
  const unsubscribe = store.subscribe(() => {
    notifications += 1;
  });

  store.setState({ theme: undefined });
  assert.equal(notifications, 0, 'unchanged partial state must not notify');

  const properties = { title: 'Hello' };
  store.setState({ properties });
  assert.equal(store.getState().properties, properties);
  assert.equal(notifications, 1, 'changed partial state must notify once');

  store.setState(previous => previous);
  assert.equal(notifications, 1, 'same updater state must not notify');

  let snapshotNotifications = 0;
  const unsubscribeDuringNotify = store.subscribe(() => {
    snapshotNotifications += 1;
    unsubscribeDuringNotify();
  });

  store.setState({ displayMode: 1 });
  assert.equal(snapshotNotifications, 1, 'listener should run during snapshot notification');
  store.setState({ displayMode: 2 });
  assert.equal(snapshotNotifications, 1, 'unsubscribed listener should not run again');
  assert.equal(notifications, 3, 'remaining listener should receive both display mode updates');

  unsubscribe();
  store.setState({ containerSize: { width: 10, height: 20 } });
  assert.equal(notifications, 3, 'unsubscribed listener should not receive later updates');
});
