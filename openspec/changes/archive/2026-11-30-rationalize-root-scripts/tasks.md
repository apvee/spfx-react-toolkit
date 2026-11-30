# Tasks

## 1. Documentation verification

- [x] 1.1 Reuse the validated documentation graph and model in `verify:public-docs` and existing export projections. Run `npm run verify:public-docs` and confirm all 96 artifacts and 578 clean-entry exports still pass against the same source baseline. Record wall time as a local observation.
- [x] 1.2 Move the legacy link regression to the canonical verifier, including duplicate headings, explicit anchors, fenced code and missing targets. Remove the obsolete helpers and unused alias after checking callers. Run `node --test tests/documentation-tooling.test.cjs tests/documentation-guides.test.cjs tests/generated-tooling.test.cjs` and `npm run generated:check` to confirm the scoped behavior and output freshness.

## 2. Package and localization diagnostics

- [x] 2.1 Share ANSI stripping and literal inner-build failure recognition. Keep raw logs, exit classifications, warnings, signals and evidence fields with each caller. Run `node --test tests/localization-spfx-package.test.cjs tests/package-artifact-lifecycle.test.cjs tests/api-compatibility.test.cjs` and verify the success, nested failure and spawn error paths. Run the existing opt-in localization matrix when its installed consumer is available and record that boundary separately.

## 3. Runtime store test migration

- [x] 3.1 Move the exact compile-and-assert probe to `tests/runtime-store.test.cjs`. Point `verify:runtime-store` to the new Node test, remove its separate invocation from `verify` and delete the old file. Run `npm run verify:runtime-store` and `node --test tests/runtime-store.test.cjs tests/monorepo.test.cjs`. Confirm that all existing assertions, temporary cleanup and the focused npm command work from the same checkout.
- [x] 3.2 Verify the changed root gate on the built workspace with `npm run verify`. Confirm the runtime store test appears exactly once in the aggregate run and the remaining verification commands still run in their established order.

## Verification evidence

- `npm run verify:public-docs` passed with 96 artifacts and 578 clean-entry exports. Observed wall time was 72.44 seconds. The baseline and this run are local observations.
- The documentation tooling, guides and generated tooling suites passed 39 tests. `npm run generated:check` passed after the refactor.
- The localization, package artifact lifecycle and API compatibility suites passed 213 tests and skipped the opt-in SPFx Gulp matrix because an installed consumer was unavailable. Controlled package failures also confirmed retained raw logs, markers, process status and signals.
- `npm run verify:runtime-store` passed. The runtime store and monorepo suites passed three tests. Static comparison found all 12 original assertions in the migrated test.
- `npm run build:library` passed before the aggregate gate.
- The first aggregate run exposed remaining anchor helper consumers in three documentation suites and two pre-existing test mismatches with the source viewer. All 53 tests in the affected documentation suites and all 29 tests in the host policy and Shell suites passed after updating those test callers and expectations.
- `npm run verify` passed on the second run. The Node suite passed 4,842 tests and skipped the opt-in SPFx Gulp matrix. The runtime store case appeared once. The log confirmed the established order through typecheck, lint, example coverage, demo reachability, public documentation, API compatibility and import graph verification. Lint reported 28 warnings and zero errors.
