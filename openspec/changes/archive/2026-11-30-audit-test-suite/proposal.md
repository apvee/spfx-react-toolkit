# Proposal

## Why

The root Node suite covers behavior, public types, demos and tooling. Related checks run through workspace scripts, CI and browser commands, so their coverage must be compared before deciding what can be removed.

## What Changes

- Inventory every file in `tests/` by role, contract, consumers and execution entry point. Record prerequisites and opt-in conditions.
- Record evidence for retaining, consolidating, retiring or investigating candidates. Capture runnable baselines for the affected groups and identify gaps.
- Use the inventory to confirm the scope and order of five separate changes. Start with demo checks, then cover type-test setup, Key Value Store demos, build and package tests, and browser checks.

## Capabilities

### New Capabilities

- `test-suite-maintenance` — Evidence required to map and rationalize the repository test suite while preserving regression coverage.

### Modified Capabilities

## Impact

- Root tests, harnesses, fixtures and browser tooling are reviewed with npm scripts, verification commands, CI and maintained contributor guidance.
- The inventory and decisions inform the follow-up changes. Existing test and tooling behavior provides the baseline.
