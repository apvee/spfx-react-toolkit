# Tasks

## 1. Shared type-test setup

- [x] 1.1 Compare the current compiler options, roots and diagnostic assertions in the three initial suites. Identify intentional per-suite inputs and record differences before migrating.
- [x] 1.2 Reuse a single compiler setup for AutoSkeleton, Pagination and Form. Run `node --test tests/auto-skeleton-types.test.cjs tests/pagination-types.test.cjs tests/form-types.test.cjs` and confirm each still compiles its exact fixture roots, including its negative type cases and intentional native-resource declarations.
- [x] 1.3 Confirm diagnostics still identify the failing fixture with a disposable invalid-input probe when the helper changes failure formatting or handling. Apply the same comparison and targeted verification to any additional suite included by the audit.

## Workflow follow-up

- Verify and archive this change before applying `consolidate-key-value-store-demo-tests`.
