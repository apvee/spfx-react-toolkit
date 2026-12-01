# Tasks

## 1. Root script cleanup

- [x] 1.1 Remove `prepublishOnly` and `verify:bundle-contract` from the root `package.json`. Confirm the public library hook, direct diagnostic CLI, dependency declarations and remaining npm scripts match their existing contracts. Run the CLI argument checks in `tests/bundle-contract.test.cjs`.
- [x] 1.2 Identify the library publish hook in `docs/_sources/development/verification.md`. Run `npm run generated:sync`, review the source and artifact diff, then run `npm run generated:check`.

## 2. CI build and sample packaging

- [x] 2.1 Update `.github/workflows/verify.yml` to run the sample workspace's `bundle:ship` and `package:solution` after `npm run verify`. Use the existing browser metadata advisory preload and check each command's output for Gulp inner failures. Update and run the existing ordered workflow test in `tests/documentation-build.test.cjs`. Verify the pre-build checks, tarball gate and artifact upload paths including the failure-report upload.
- [x] 2.2 Exercise the affected workflow locally with `npm run build`, `npm run verify`, `npm run bundle:ship --workspace @apvee/spfx-react-toolkit-test` and `npm run package:solution --workspace @apvee/spfx-react-toolkit-test` in order. Check that the release steps reuse the compiled library and produce a fresh sample `.sppkg`. Record the local evidence and the status of the hosted Linux workflow checks.

## Verification evidence

- Both focused bundle CLI argument tests and the CI command ordering test passed. The manifest comparison confirmed the two root script removals. The workflow comparison confirmed the new ship commands and preserved pre-build checks, the isolated tarball gate and both artifact uploads.
- `npm run generated:sync` and `npm run generated:check` passed. The generated diff updates the development verification page to match its editorial source.
- `npm run build` passed with a development bundle on Node 22.20.0. The compiled library snapshot contained 2,140 files.
- `npm run verify` passed with 4,842 test passes, zero failures and one skipped opt-in Gulp matrix. The updated workflow test also passed after adding the ship output guard.
- The direct ship bundle initially printed an inner failure for the locked browser metadata age advisories despite its npm exit status. The exact CI ship step passed locally with the existing preload and output parser, and a controlled status-zero inner failure stopped it before packaging. The new `.sppkg` contained 9,889,591 bytes and passed `unzip -tq`. The library snapshot, including file contents and timestamps, matched the initial build throughout verification and sample packaging.
- The hosted Linux workflow and `npm run verify:package` were not executed for this local check. The workflow comparison confirmed their existing isolated checks and artifact configuration.
