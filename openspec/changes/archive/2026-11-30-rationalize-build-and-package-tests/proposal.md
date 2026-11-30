# Proposal

## Why

Build, generation and packaging checks exercise different boundaries and can repeat expensive setup. Timing and comparing those checks by boundary will show where reuse or consolidation is worthwhile.

## What Changes

- Compare generation lifecycle probes, copied library and app builds, and packed-consumer checks by input, execution mode and failure they detect.
- Share setup or consolidate assertions when the same boundary and failure remain covered. Record timings and retain distinct checks where needed.
- Preserve explicit generation checks, real library and sample compilation, and existing package and CI verification contracts.

## Capabilities

### New Capabilities

### Modified Capabilities

## Impact

- Initial candidates are `tests/documentation-build.test.cjs`, `tests/executable-examples-build.test.cjs` and package-related test suites.
- Root npm commands, CI, the packed SPFx consumer, and `verification-artifacts` provide the contracts against which this change is checked.
