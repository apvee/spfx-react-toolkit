# Proposal

## Why

`tests/fixtures/sx-types.ts` has no consumer in the repository's test, build or verification entry points. Both active package fixtures already contain its complete type probe, so the standalone fixture duplicates maintained source.

## What Changes

- Remove `tests/fixtures/sx-types.ts`.
- Confirm the public and deep import type probes still compile and their package verification entry point still selects both fixtures.

## Capabilities

### New Capabilities

### Modified Capabilities

## Impact

- One unused fixture under `tests/fixtures/`.
- The package fixtures and existing SX test entry points retain ownership of their checks.
