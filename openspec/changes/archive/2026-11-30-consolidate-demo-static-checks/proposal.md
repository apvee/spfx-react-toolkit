# Proposal

## Why

Pagination checks three modes twice in the same fixture. Pagination, DataGrid and DescriptionList also repeat a shared presentation check.

## What Changes

- Remove the repeated Pagination mode assertion from one location.
- Consolidate the shared `DemoCard` region check across Pagination, DataGrid and DescriptionList.
- Preserve fixture-specific structure checks, canonical scenario discovery and runtime behavior checks.

## Capabilities

### New Capabilities

### Modified Capabilities

## Impact

- `tests/demo-pagination.test.cjs`, `tests/demo-data-grid.test.cjs`, and `tests/demo-description-list.test.cjs`.
- The generated examples, coverage CLI and runtime suites serve as independent verification.
