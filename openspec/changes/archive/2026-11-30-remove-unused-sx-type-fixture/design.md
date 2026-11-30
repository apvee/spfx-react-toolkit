# Design

## Context

The root Node runner discovers `tests/*.test.cjs`. Fixtures are reached through explicit imports and paths, project configurations, or bounded directory scans. The package verifier copies `sx-package-public.ts` and `sx-package-deep.ts` into its independent consumer and compiles both.

## Goals / Non-Goals

Remove the unused SX source fixture while preserving the package declaration checks and all active test entry points.

## Decisions

- Limit removal to `tests/fixtures/sx-types.ts`. Static searches found no callers, and none of the 16 versioned TypeScript configurations selects it as a root. The SX measurement script discovers type roots under `tests/fixtures/sx-bundle/`.
- Keep both package fixtures. After normalizing the source import to the corresponding public or deep package entry point, the entire standalone fixture is an exact prefix of each active fixture. Both also cover additional hook contracts.
- Preserve fixtures with indirect consumers. The documentation snapshots, namespace ownership declaration, guide asset and browser boundary files found during the scan are selected by templates, imports or an escaped Markdown link.

## Risks / Trade-offs

A path search by itself can miss dynamic consumers. Pair the source search with entry point and TypeScript configuration inspection. Verify the retained checks with the scoped SX suites and local type probe command in the tasks.

## Baseline

- All three targeted SX suites passed 36 tests.
- Both package type fixtures passed the standalone no-emit TypeScript command using local package declarations. The installed-consumer CI gate is a separate verification boundary.
