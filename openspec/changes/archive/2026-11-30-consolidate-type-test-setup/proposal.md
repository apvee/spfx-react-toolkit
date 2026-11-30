# Proposal

## Why

Several public type suites configure the same TypeScript compiler options and render diagnostics in similar ways. Sharing that setup can reduce duplication while keeping each fixture's type environment explicit.

## What Changes

- Consolidate compiler setup for AutoSkeleton, Pagination and Form type tests.
- Consider other suites where the inventory establishes the same configuration and diagnostic contract.
- Keep explicit compiler roots, isolated programs, negative type cases and per-suite diagnostics.

## Capabilities

### New Capabilities

### Modified Capabilities

## Impact

- Root type test entry points and a test-only helper.
- Existing typed fixtures, public contracts and workspace typecheck commands continue to serve their respective consumers.
