function parseBuildOutput({ stdout, stderr }) {
  const output = ((stdout ?? '') + '\n' + (stderr ?? '')).replace(/\x1b\[[0-?]*[ -/]*[@-~]/g, '');
  const failureMarkers = output.match(/The build failed[^\n]*|Exiting with exit code:\s*[1-9]\d*[^\n]*|Error - [^\n]*/g) ?? [];
  return { output, failureMarkers };
}

module.exports = { parseBuildOutput };
