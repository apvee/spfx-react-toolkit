'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { createPackageArtifacts } = require('../scripts/verification/package-artifacts.internal.cjs');
const { runInstalledGates } = require('../scripts/verification/bundle-contract.internal.cjs');
function fixture(t) {
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'package-lifecycle-test-'));
  t.after(() => fs.rmSync(directory, { recursive: true, force: true }));
  return directory;
}
function write(file, value) {
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, typeof value === 'string' ? value : JSON.stringify(value));
}
function read(file) { return JSON.parse(fs.readFileSync(file, 'utf8')); }
function reportDirectory(destination) {
  const manifest = read(path.join(destination, 'package-evidence.json'));
  return path.join(fs.realpathSync(destination), manifest.reportDirectory ?? '');
}

for (const phase of ['copy', 'manifest']) {
  test(`an interrupted ${phase} preserves the previously published report set`, t => {
    const destination = fs.realpathSync(fixture(t));
    const manifestFile = path.join(destination, 'package-evidence.json');
    const first = createPackageArtifacts({ destination });
    write(path.join(first.reports, 'build.stdout.log'), 'first run');
    first.finalize({ passed: true });
    const previousManifest = fs.readFileSync(manifestFile, 'utf8');
    const previousReports = reportDirectory(destination);
    const second = createPackageArtifacts({ destination });
    write(path.join(second.reports, 'build.stdout.log'), 'second run');
    write(path.join(second.reports, 'diagnostic.stderr.log'), 'new diagnostic');
    const injected = Object.assign(new Error('simulated evidence write failure'), { code: 'ENOSPC' });
    const operation = phase === 'copy' ? 'copyFileSync' : 'renameSync';
    const original = fs[operation];
    let copies = 0;
    const mock = t.mock.method(fs, operation, (source, target, ...options) => {
      if (phase === 'manifest' ? target === manifestFile : target.startsWith(destination + path.sep) && ++copies === 2) throw injected;
      return original(source, target, ...options);
    });
    try {
      assert.throws(() => second.finalize({ passed: false }), { code: 'ENOSPC' });
    } finally {
      mock.mock.restore();
    }
    assert.equal(fs.readFileSync(manifestFile, 'utf8'), previousManifest);
    assert.equal(fs.readFileSync(path.join(previousReports, 'build.stdout.log'), 'utf8'), 'first run');
    assert.equal(read(path.join(previousReports, 'package-run.json')).runId, first.runId);
    assert.equal(fs.existsSync(path.join(previousReports, 'diagnostic.stderr.log')), false);
    assert.equal(fs.existsSync(second.work), false);
    assert.equal(fs.existsSync(path.join(destination, 'runs', second.runId)), false);
    assert.equal(fs.existsSync(path.join(destination, '.package-evidence-lock')), false);

    const third = createPackageArtifacts({ destination });
    third.finalize({ passed: true });
    assert.equal(read(path.join(reportDirectory(destination), 'package-run.json')).runId, third.runId);
    assert.equal(fs.existsSync(previousReports), false);
  });
}

for (const keepArtifacts of [false, true]) {
  test(`package gate failure preserves diagnostics and gate outcomes; keepArtifacts=${keepArtifacts}`, async t => {
    const destination = fixture(t);
    const lifecycle = createPackageArtifacts({ destination, keepArtifacts });
    t.after(() => fs.rmSync(lifecycle.work, { recursive: true, force: true }));
    const failures = [];
    const called = [];
    await runInstalledGates({ consumerRoot: '/consumer', outputDir: lifecycle.artifacts, failures,
      bundle: async ({ outputDir }) => {
        called.push('bundle');
        write(path.join(outputDir, 'bundle-report.json'), { complete: false, passed: false, errors: ['compiler failed'] });
        write(path.join(outputDir, 'assets/entry.js'), 'compiled bytes');
        write(path.join(outputDir, 'stats.json'), { modules: ['raw statistics'] });
        throw new Error('compiler failed');
      },
      runtime: async () => { called.push('runtime'); throw new Error('preflight runtime provenance'); },
      mutations: async () => { called.push('mutations'); return { complete: true, passed: true }; },
      independent: async () => called.push('independent') });
    write(path.join(lifecycle.reports, 'consumer-result.json'), { failures });
    lifecycle.finalize({ passed: false });
    assert.deepEqual(called, ['bundle', 'runtime', 'mutations', 'independent']);
    assert.equal(failures.length, 2);
    const reports = reportDirectory(destination);
    const report = read(path.join(reports, 'bundle/bundle-report.json'));
    assert.deepEqual(report.errors, ['compiler failed']);
    assert.equal(report.runId, lifecycle.runId);
    assert.equal(report.artifactAvailability.retained, keepArtifacts);
    assert.equal(read(path.join(reports, 'package-run.json')).passed, false);
    assert.equal(read(path.join(reports, 'consumer-result.json')).failures[1].message, 'preflight runtime provenance');
    assert.equal(fs.existsSync(path.join(reports, 'bundle/assets')), false);
    assert.equal(fs.existsSync(path.join(reports, 'bundle/stats.json')), false);
    assert.equal(fs.existsSync(lifecycle.work), keepArtifacts);
    if (keepArtifacts) assert.equal(fs.existsSync(path.join(report.artifactAvailability.reportDirectory, 'assets/entry.js')), true);
  });
}
test('successive reports replace only the preceding owned files, including after preflight failure', t => {
  const destination = fixture(t);
  write(path.join(destination, 'unrelated/notes.txt'), 'preserve');
  const first = createPackageArtifacts({ destination });
  write(path.join(first.reports, 'consumer-result.json'), { passed: true });
  write(path.join(first.reports, 'consumer-path.txt'), '/old-consumer\n');
  write(path.join(first.artifacts, 'localization/helper.stdout.log'), 'useful log');
  first.finalize({ passed: true });
  assert.equal(fs.existsSync(first.work), false);
  const previousReports = reportDirectory(destination);
  assert.equal(read(path.join(previousReports, 'package-run.json')).passed, true);
  const second = createPackageArtifacts({ destination });
  write(path.join(second.reports, '01-build.stderr.log'), 'preflight failure');
  second.finalize({ passed: false, failure: { message: 'build failed' } });
  assert.equal(fs.existsSync(second.work), false);
  const reports = reportDirectory(destination);
  assert.equal(fs.existsSync(previousReports), false);
  assert.equal(fs.existsSync(path.join(reports, 'consumer-result.json')), false);
  assert.equal(fs.existsSync(path.join(reports, 'consumer-path.txt')), false);
  assert.equal(fs.existsSync(path.join(reports, 'localization/helper.stdout.log')), false);
  assert.equal(fs.readFileSync(path.join(destination, 'unrelated/notes.txt'), 'utf8'), 'preserve');
  assert.equal(read(path.join(reports, 'package-run.json')).runId, second.runId);
  assert.equal(read(path.join(reports, 'package-run.json')).failure.message, 'build failed');
  assert.equal(fs.readFileSync(path.join(reports, '01-build.stderr.log'), 'utf8'), 'preflight failure');
});
test('publication migrates the former manifest-owned files without removing unrelated files', t => {
  const destination = fixture(t);
  const legacyFiles = ['package-run.json', path.join('runtime', 'runtime-report.json')];
  for (const relative of legacyFiles) write(path.join(destination, relative), { runId: 'legacy' });
  write(path.join(destination, 'package-evidence.json'), { schemaVersion: 1, runId: 'legacy', files: legacyFiles });
  write(path.join(destination, 'runtime/notes.txt'), 'preserve');

  const lifecycle = createPackageArtifacts({ destination });
  lifecycle.finalize({ passed: true });

  const manifest = read(path.join(destination, 'package-evidence.json'));
  assert.equal(manifest.schemaVersion, 2);
  assert.equal(read(path.join(reportDirectory(destination), 'package-run.json')).runId, lifecycle.runId);
  assert.ok(legacyFiles.every(relative => !fs.existsSync(path.join(destination, relative))));
  assert.equal(fs.readFileSync(path.join(destination, 'runtime/notes.txt'), 'utf8'), 'preserve');
});
for (const keepArtifacts of [false, true]) {
  test(`published artifact links describe availability and report links stay durable; keepArtifacts=${keepArtifacts}`, t => {
    const destination = fixture(t);
    const lifecycle = createPackageArtifacts({ destination, keepArtifacts });
    t.after(() => fs.rmSync(lifecycle.work, { recursive: true, force: true }));
    const runtime = path.join(lifecycle.artifacts, 'runtime');
    write(path.join(runtime, 'probe/entry.js'), 'compiled');
    write(path.join(runtime, 'stats.json.gz'), 'statistics');
    write(path.join(runtime, 'runtime-report.json'), { probes: [{ bundlePath: path.join(runtime, 'probe/entry.js'), statsFile: 'stats.json.gz' }] });
    write(path.join(lifecycle.artifacts, 'mutations/mutation-report.json'), { mutations: [{ evidence: { reportFile: path.join(runtime, 'runtime-report.json') } }] });
    lifecycle.finalize({ passed: true });
    const reports = reportDirectory(destination);
    const report = read(path.join(reports, 'runtime/runtime-report.json'));
    for (const field of ['bundlePath', 'statsFile']) {
      assert.equal(report.probes[0][field] !== undefined, keepArtifacts);
      if (keepArtifacts) assert.equal(fs.existsSync(report.probes[0][field]), true);
    }
    const mutation = read(path.join(reports, 'mutations/mutation-report.json'));
    assert.equal(mutation.mutations[0].evidence.reportFile, path.join(reports, 'runtime/runtime-report.json'));
    assert.equal(fs.existsSync(mutation.mutations[0].evidence.reportFile), true);
  });
}
test('publication rejects symlink traversal and cleans its work without touching external files', t => {
  const destination = fixture(t);
  const external = fixture(t);
  write(path.join(external, 'bundle-report.json'), 'untouched');
  fs.symlinkSync(external, path.join(destination, 'runs'));
  const lifecycle = createPackageArtifacts({ destination });
  write(path.join(lifecycle.artifacts, 'bundle/bundle-report.json'), { passed: true });
  assert.throws(() => lifecycle.finalize({ passed: true }), /symlink/);
  assert.equal(fs.readFileSync(path.join(external, 'bundle-report.json'), 'utf8'), 'untouched');
  assert.deepEqual(fs.readdirSync(external), ['bundle-report.json']);
  assert.equal(fs.existsSync(lifecycle.work), false);
});
test('simultaneous publication lock refuses a mixed report set and preserves another run lock', t => {
  const destination = fixture(t);
  fs.mkdirSync(path.join(destination, '.package-evidence-lock'));
  write(path.join(destination, 'sentinel.json'), 'unchanged');
  const lifecycle = createPackageArtifacts({ destination });
  assert.throws(() => lifecycle.finalize({ passed: true }), { code: 'EEXIST' });
  assert.equal(fs.existsSync(lifecycle.work), false);
  assert.equal(fs.existsSync(path.join(destination, '.package-evidence-lock')), true);
  assert.equal(fs.readFileSync(path.join(destination, 'sentinel.json'), 'utf8'), 'unchanged');
});
for (const keepConsumer of [false, true]) for (const keepArtifacts of [false, true]) {
  test(`package entry point finalizes preflight errors independently; consumer=${keepConsumer}, artifacts=${keepArtifacts}`, async t => {
    const destination = fixture(t);
    const script = path.resolve(__dirname, '../scripts/verification/verify-package.cjs');
    const localRequire = require('node:module').createRequire(script);
    const boundary = { env: { SPFX_PACKAGE_EVIDENCE: destination,
      SPFX_KEEP_CONSUMER: keepConsumer ? '1' : '0', SPFX_KEEP_PACKAGE_ARTIFACTS: keepArtifacts ? '1' : '0' },
    stdout: { write() {} }, stderr: { write() {} } };
    const source = fs.readFileSync(script, 'utf8').replace(/main\(\)\.catch[\s\S]*$/, 'return { main, temp, lifecycle, evidence };');
    const api = new Function('require', '__dirname', 'process', 'console', source)(key => key === 'node:child_process'
      ? { spawnSync: () => ({ status: 41, stdout: '', stderr: 'controlled build failure' }) }
      : localRequire(key), path.dirname(script), boundary, { log() {} });
    t.after(() => {
      fs.rmSync(api.temp, { recursive: true, force: true });
      fs.rmSync(api.lifecycle.work, { recursive: true, force: true });
    });
    // Prepare a consumer fixture to exercise the finalization contract even
    // though this controlled command fails before installing a real consumer.
    const consumer = path.join(api.temp, 'consumer');
    fs.mkdirSync(consumer);
    const shipBundle = path.join(consumer, 'dist/ship.js');
    const solution = path.join(consumer, 'sharepoint/solution/consumer.sppkg');
    write(shipBundle, 'ship bundle');
    write(solution, 'solution package');
    write(path.join(api.evidence, 'consumer-path.txt'), consumer + '\n');
    await assert.rejects(api.main(), /npm run build:library failed/);
    const reports = reportDirectory(destination);
    const report = read(path.join(reports, 'package-run.json'));
    assert.equal(report.passed, false);
    assert.match(report.failure.message, /npm run build:library failed/);
    assert.equal(report.consumerAvailability.retained, keepConsumer);
    assert.equal(report.artifactAvailability.retained, keepArtifacts);
    assert.equal(fs.existsSync(consumer), keepConsumer);
    assert.equal(fs.existsSync(shipBundle), keepConsumer);
    assert.equal(fs.existsSync(solution), keepConsumer);
    assert.equal(fs.existsSync(api.lifecycle.work), keepArtifacts);
    if (keepConsumer) assert.equal(fs.existsSync(fs.readFileSync(path.join(reports, 'consumer-path.txt'), 'utf8').trim()), true);
    assert.equal(read(path.join(reports, 'commands.json'))[0].status, 41);
    assert.equal(fs.readFileSync(path.join(reports, '01-run-buildlibrary.stderr.log'), 'utf8'), 'controlled build failure');
  });
}

test('an explicitly selected evidence directory alias resolves once while descendant links remain guarded', t => {
  const parent = fixture(t);
  const actual = fixture(t);
  const alias = path.join(parent, 'alias');
  fs.symlinkSync(actual, alias);
  const lifecycle = createPackageArtifacts({ destination: alias });
  lifecycle.finalize({ passed: true });
  assert.equal(read(path.join(reportDirectory(actual), 'package-run.json')).runId, lifecycle.runId);
  assert.equal(fs.existsSync(lifecycle.work), false);
});
test('an evidence alias cannot point into the temporary consumer', t => {
  const parent = fixture(t);
  const consumerRoot = fixture(t);
  const alias = path.join(parent, 'alias');
  fs.symlinkSync(consumerRoot, alias);
  assert.throws(() => createPackageArtifacts({ destination: alias, consumerRoot }), /outside temporary consumer/);
  assert.deepEqual(fs.readdirSync(consumerRoot), []);
});
