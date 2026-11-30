# Tasks

## 1. Demo structure checks

- [x] 1.1 Remove the second mode assertion from `demo-pagination.test.cjs`. Verify its fixture test still asserts all four modes and the catalogue test still checks the canonical scenarios.
- [x] 1.2 Consolidate the shared `DemoCard` assertions for DataGrid, DescriptionList and Pagination. Run the three `demo-*.test.cjs` files explicitly and confirm each fixture's result is identifiable.
- [x] 1.3 Resolve the Pagination Product by canonical catalogue entry and keep its structural assertions. Verify that the exact emitted scenario remains selected and covered by the static Pagination suite.

## 2. Coverage across boundaries

- [x] 2.1 Run `npm run verify:examples` and `node --test tests/executable-examples-pagination-imports.test.cjs` with their documented prerequisites. Confirm that example coverage and runtime mode checks still run independently and record any unavailable check.

## Workflow follow-up

- Verify and archive this change before applying `consolidate-type-test-setup`.
