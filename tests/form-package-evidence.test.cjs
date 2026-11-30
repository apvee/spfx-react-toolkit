const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');

test('package verification records long shared-peer commands without exceeding filename limits or losing arguments', () => {
  const script = path.resolve(__dirname, '../scripts/verification/verify-package.cjs');
  const localRequire = require('node:module').createRequire(script);
  const evidence = fs.mkdtempSync(path.join(os.tmpdir(), 'form-package-evidence-'));
  const processBoundary = { env: { SPFX_PACKAGE_EVIDENCE: evidence }, stdout: { write() {} }, stderr: { write() {} } };
  const source = fs.readFileSync(script, 'utf8').replace(/main\(\)\.catch[\s\S]*$/, 'return { run, temp, evidence, lifecycle };');
  let temporary;
  let work;
  try {
    const api = new Function('require', '__dirname', 'process', source)(key => key === 'node:child_process'
      ? { spawnSync: () => ({ status: 0, signal: undefined, stdout: 'peer tree', stderr: '' }) }
      : localRequire(key), path.dirname(script), processBoundary);
    temporary = api.temp;
    work = api.lifecycle.work;
    const common = ['ls', '--parseable', '--all', ...Array.from({ length: 20 }, (_, index) => `@fluentui/shared-peer-name-${index}`)];
    api.run([...common, 'first'], process.cwd());
    api.run([...common, 'second'], process.cwd());
    const files = fs.readdirSync(api.evidence).filter(file => file.endsWith('.stdout.log'));
    assert.equal(files.length, 2);
    assert.ok(files.every(file => Buffer.byteLength(file) < 255));
    assert.ok(files.every(file => fs.readFileSync(path.join(api.evidence, file), 'utf8') === 'peer tree'));
    const commands = JSON.parse(fs.readFileSync(path.join(api.evidence, 'commands.json'), 'utf8'));
    assert.deepEqual(commands.map(command => command.args), [[...common, 'first'], [...common, 'second']]);
  } finally {
    fs.rmSync(evidence, { recursive: true, force: true });
    if (work) fs.rmSync(work, { recursive: true, force: true });
    if (temporary) fs.rmSync(temporary, { recursive: true, force: true });
  }
});

test('declaration comparison strips only source scenarios and preserves all emitted usage documentation', t => {
  const ts = require('typescript');
  const script = path.resolve(__dirname, '../scripts/verification/verify-package.cjs');
  const source = fs.readFileSync(script, 'utf8').replace(/main\(\)\.catch[\s\S]*$/, 'return { normalizeDeclarationDocs, temp, lifecycle };');
  const destination = fs.mkdtempSync(path.join(os.tmpdir(), 'declaration-doc-evidence-'));
  const api = new Function('require', '__dirname', 'process', source)(require('node:module').createRequire(script), path.dirname(script), { env: { SPFX_PACKAGE_EVIDENCE: destination } });
  t.after(() => {
    for (const directory of [destination, api.temp, api.lifecycle.work]) fs.rmSync(directory, { recursive: true, force: true });
  });
  function normalize(comment, sourceOwned) {
    const parsed = ts.createSourceFile('contract.ts', `${comment}\nexport declare function useExample(): void;`, ts.ScriptTarget.Latest, true);
    return api.normalizeDeclarationDocs(parsed.statements[0], parsed, sourceOwned);
  }
  const retained = '/**\n * Kept description.\n * @example\n * ```ts\n * useExample();\n * ```\n';
  const scenario = ' * @scenario Local probe\n * ```tsx\n * function Demo() { return <div />; }\n * ```\n';
  const original = retained + scenario + ' */';
  const expected = normalize(original, true);
  assert.equal(expected, normalize(retained + ' */', false));
  assert.notEqual(expected, normalize(original, false), 'a leaked emitted scenario must fail comparison');
  assert.notEqual(expected, normalize(retained.replace('useExample();', 'useChanged();') + ' */', false), 'changed usage examples must fail comparison');
  assert.notEqual(expected, normalize(retained.replace('Kept description.', 'Changed description.') + ' */', false), 'other documentation changes must fail comparison');
  assert.equal(normalize('/**\n' + scenario + ' */', true), normalize('', false), 'scenario-only comments match absent emitted comments');
  const withSiblingTag = retained + scenario + ' * @remarks Kept constraints.\n */';
  assert.equal(normalize(withSiblingTag, true), normalize(retained + ' * @remarks Kept constraints.\n */', false));
});
