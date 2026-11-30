'use strict';

const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const crypto = require('node:crypto');

const manifestName = 'package-evidence.json';
const runDirectoryName = 'runs';
const runIdPattern = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/u;
function filesBelow(directory, prefix = '') {
  return fs.readdirSync(directory, { withFileTypes: true }).flatMap(entry => {
    const relative = path.join(prefix, entry.name);
    if (entry.isSymbolicLink()) return [];
    return entry.isDirectory() ? filesBelow(path.join(directory, entry.name), relative) : [relative];
  });
}
function assertSafeDestination(directory, relative) {
  if (path.isAbsolute(relative) || relative.split(/[\\/]/).some(part => part === '..' || part === '')) throw new Error(`Unsafe package evidence path: ${relative}`);
  let current = path.resolve(directory);
  // The explicitly selected destination may have symlinked ancestors (for
  // example macOS /var). Never follow links within the report set itself.
  for (const part of [undefined, ...relative.split(path.sep)]) {
    if (part !== undefined) current = path.join(current, part);
    try {
      if (fs.lstatSync(current).isSymbolicLink()) throw new Error(`Package evidence cannot traverse a symlink: ${current}`);
    } catch (error) {
      if (error.code !== 'ENOENT') throw error;
    }
  }
}

function createPackageArtifacts({ destination, keepArtifacts = false, consumerRoot }) {
  const work = fs.realpathSync(fs.mkdtempSync(path.join(os.tmpdir(), 'spfx-package-artifacts-')));
  const reports = path.join(work, 'reports');
  const artifacts = path.join(work, 'artifacts');
  const runId = crypto.randomUUID();
  try {
    fs.mkdirSync(reports);
    fs.mkdirSync(artifacts);
    // An explicit root alias is supported (including macOS /tmp). Resolve it
    // once, then refuse all symlink traversal below this chosen boundary.
    fs.mkdirSync(destination, { recursive: true });
    destination = fs.realpathSync(destination);
    for (const ownedRoot of [work, consumerRoot].filter(Boolean)) {
      const canonicalRoot = fs.realpathSync(ownedRoot);
      if (destination === canonicalRoot || destination.startsWith(canonicalRoot + path.sep)) {
        throw new Error('Package evidence must remain outside temporary consumer and artifact workspaces');
      }
    }
  } catch (error) {
    fs.rmSync(work, { recursive: true, force: true });
    throw error;
  }
  const availability = { retained: keepArtifacts, directory: keepArtifacts ? artifacts : undefined };
  function collect(published) {
    for (const relative of filesBelow(artifacts)) {
      if (!/(?:^|[/\\])(?:bundle-report|runtime-report|mutation-report|report)\.json$|\.log$/.test(relative)) continue;
      const target = path.join(reports, relative);
      fs.mkdirSync(path.dirname(target), { recursive: true });
      fs.copyFileSync(path.join(artifacts, relative), target);
    }
    for (const relative of filesBelow(reports).filter(file => file.endsWith('.json'))) {
      const file = path.join(reports, relative);
      const value = JSON.parse(fs.readFileSync(file, 'utf8'));
      if (value && !Array.isArray(value) && /(?:^|[/\\])(?:package-run|consumer-result|bundle-report|runtime-report|mutation-report|report)\.json$/.test(relative)) {
        value.runId = runId;
        value.artifactAvailability = { ...availability, reportDirectory: keepArtifacts && fs.existsSync(path.join(artifacts, relative)) ? path.dirname(path.join(artifacts, relative)) : undefined };
        // These paths describe build output rather than assessment provenance.
        const visit = item => {
          if (!item || typeof item !== 'object') return;
          for (const [key, child] of Object.entries(item)) {
            if (key === 'reportFile' && typeof child === 'string' && child.startsWith(artifacts + path.sep)) {
              item[key] = path.join(published, path.relative(artifacts, child));
            } else if (['bundlePath', 'statsFile', 'artifactDirectory'].includes(key) && typeof child === 'string') {
              item[key] = keepArtifacts ? path.resolve(path.dirname(path.join(artifacts, relative)), child) : undefined;
            } else visit(child);
          }
        };
        visit(value);
        fs.writeFileSync(file, JSON.stringify(value, undefined, 2) + '\n');
      }
    }
  }
  function finalize(result) {
    const reportDirectory = path.join(runDirectoryName, runId);
    const published = path.join(destination, reportDirectory);
    const manifestFile = path.join(destination, manifestName);
    let locked = false;
    let created = false;
    let committed = false;
    const lock = path.join(destination, '.package-evidence-lock');
    try {
      fs.writeFileSync(path.join(reports, 'package-run.json'), JSON.stringify({ schemaVersion: 1, ...result, runId, artifactAvailability: availability }, undefined, 2) + '\n');
      collect(published);
      assertSafeDestination(destination, manifestName);
      assertSafeDestination(destination, reportDirectory);
      fs.mkdirSync(destination, { recursive: true });
      fs.mkdirSync(lock);
      locked = true;
      const previous = fs.existsSync(manifestFile) ? JSON.parse(fs.readFileSync(manifestFile, 'utf8')) : undefined;
      if (previous && ![1, 2].includes(previous.schemaVersion)) throw new Error('Unsupported package evidence manifest version');
      if (previous?.schemaVersion === 2) {
        if (!runIdPattern.test(previous.runId) || previous.reportDirectory !== path.join(runDirectoryName, previous.runId)) {
          throw new Error('Invalid package evidence report directory');
        }
        assertSafeDestination(destination, previous.reportDirectory);
      } else {
        for (const relative of previous?.files ?? []) assertSafeDestination(destination, relative);
      }

      // Copy into a new directory on the destination volume. Readers can
      // keep using the old manifest until the complete new set is committed.
      fs.mkdirSync(path.dirname(published), { recursive: true });
      fs.mkdirSync(published);
      created = true;
      const files = filesBelow(reports);
      for (const relative of files) {
        const target = path.join(published, relative);
        fs.mkdirSync(path.dirname(target), { recursive: true });
        fs.copyFileSync(path.join(reports, relative), target);
      }
      const stagedManifest = path.join(published, manifestName);
      fs.writeFileSync(stagedManifest, JSON.stringify({ schemaVersion: 2, runId, reportDirectory, files, artifactAvailability: availability }, undefined, 2) + '\n');
      fs.renameSync(stagedManifest, manifestFile);
      committed = true;

      // A cleanup error after committing cannot invalidate the new report set.
      try {
        if (previous?.schemaVersion === 2) {
          fs.rmSync(path.join(destination, previous.reportDirectory), { recursive: true, force: true });
        } else {
          // The previous manifest format owned individual files at the root.
          for (const relative of previous?.files ?? []) fs.rmSync(path.join(destination, relative), { force: true });
        }
      } catch (error) {
        process.emitWarning(`Package reports were published, but previous reports could not be removed: ${error.message}`);
      }
    } finally {
      try {
        if (created && !committed) fs.rmSync(published, { recursive: true, force: true });
      } finally {
        try {
          if (locked) fs.rmdirSync(lock);
        } finally {
          if (!keepArtifacts) fs.rmSync(work, { recursive: true, force: true });
        }
      }
    }
    return published;
  }
  return { runId, work, reports, artifacts, finalize };
}
module.exports = { createPackageArtifacts };
