# Design

## Context

`documentation-build.test.cjs` checks generation CLI behavior and runs a copied library build. `executable-examples-build.test.cjs` has a lifecycle probe with process doubles and a real app compiler check. `package-artifact-lifecycle.test.cjs` covers report publication and retention failure paths. The optional Gulp ship matrix in `localization-spfx-package.test.cjs` depends on `SPFX_LOCALIZATION_CONSUMER`.

## Goals / Non-Goals

### Goals

Identify any repeated expensive setup and maintain independent evidence for each build and packaging boundary.

### Scope

Use the existing verification entry points and the `verification-artifacts` spec as baseline contracts for this test refactor.

## Decisions

- Compare metadata assertions, instrumented lifecycle probes and real builds by what would make them fail. Keep generation freshness, copied library compilation, sample consumption, package contents, installed consumer behavior and report lifecycle failures distinguishable.
- Time the selected suites and commands under comparable conditions, recording Node version, prerequisites, cache/build state and concurrency. Measure the same scope after any edit.
- Share setup only when inputs and failure isolation match. When measurements or coverage show no justified change, record the reasons for retention.

## Risks / Trade-offs

Reusing mutable build trees can hide stale inputs or leak artifacts between cases. Preserve fresh state whenever that state is part of the regression check. Report gated SPFx checks as unavailable when their prerequisites are missing.

## Audit findings

- The demonstrated overlap is in `pagination-package.test.cjs`, `stage-package.test.cjs` and `description-list-package.test.cjs`. They repeat tarball extraction, resolver and compiler setup. Each still needs its own consumer fixture, blocked private paths and canonical alias identity assertions. DescriptionList also has a distinct bundle-budget test.
- The instrumented lifecycle probe, copied library build, copied app compilation, installed-consumer matrix and publication fault injection detect different failures. Retain their independent coverage.
