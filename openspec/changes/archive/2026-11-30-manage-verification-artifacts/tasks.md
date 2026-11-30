# Tasks

## 1. Package verification lifecycle

- [x] 1.1 Route package-gate working files to a run-owned temporary directory and publish compact diagnostics from the current run. Extend the package evidence and gate orchestration tests to prove that a successful run and both preflight and gate failures preserve reports, preserve exit semantics, and clean up their work directories.
- [x] 1.2 Preserve `SPFX_PACKAGE_EVIDENCE`, `SPFX_KEEP_CONSUMER=1`, and explicit standalone diagnostic destinations. Add and document `SPFX_KEEP_PACKAGE_ARTIFACTS=1`. Verify with isolated tests that both retention options work independently, explicit report directories keep unrelated files, and retained paths resolve after finalization.

## 2. Default locations and consumers

- [x] 2.1 Move the import graph, packaging, bundle, localization, SX measurement, and browser runner defaults to `temp/verification/`. Verify the defaults against a fresh output directory and test representative explicit overrides.
- [x] 2.2 Update the CI report artifact, diagnostic consumer lookup, and evidence policy in `AGENTS.md` and the owning editorial sources. Verify that CI collects current diagnostics after success and failure and that the documented paths match the commands. Run `npm run generated:sync`, inspect the full diff, and run `npm run generated:check`.

## 3. Integration and local migration

- [x] 3.1 Run the affected package, runtime, bundle, and localization tests and representative browser or import graph checks. Verify that a default verification run can start with the legacy directory absent.
- [x] 3.2 Run `npm run verify:package` twice at the same default destination. Record both results and verify that the report set represents the current run and retains no compiled probes, raw statistics, or build trees. Confirm from a controlled failure that the useful diagnostics remain available, and inspect the CI upload path and failure condition.
- [x] 3.3 After the new behavior is verified, move the current `.docs/maintenance/` archive to a unique location outside the checkout. Verify that the archived reports and SharePoint evidence are accessible, confirm that the old path is absent, and report the archive location.

## 4. Verification follow-up

- [x] 4.1 Commit each complete package report set through the manifest and verify that injected copy and manifest replacement errors preserve the published set. Verify migration from the earlier flat manifest and a successful release of the next report set.
- [x] 4.2 Clarify the independent gate-artifact and consumer retention scopes. Verify both flags separately and together, regenerate the guides, and check the documented report lookup.

## Verification evidence

- Two consecutive default `npm run verify:package` runs passed. Each left 69 report files (13,305,465 and 13,305,461 bytes respectively). The second report set superseded the first. Both left zero probe bundles or raw compiler statistics.
- A controlled build failure exited unsuccessfully, preserved its report and stderr, and removed the temporary consumer and build workspace. The focused Node test run passed 254 tests with one opt-in case skipped.
- `npm run generated:check` passed. `npm run verify:import-graph` passed with the old maintenance path absent and left it absent.
- The historical directory was moved intact outside the checkout. Its directory identity and three evidence file fingerprints matched after the move.
- The follow-up tests reproduced a failed copy and a failed manifest replacement. Both now preserve the prior set. The CLI migrated a temporary copy of the prior evidence and published two complete reports for controlled failures. The documented manifest lookup resolved the second set.
- The follow-up Node suite passed 257 tests with one opt-in case skipped. It covered both retention flags independently and together, including the consumer's ship bundle and solution fixture. The regenerated guides passed `npm run generated:check`.
