# Design

## Context

The Pagination test reads the same isolation fixture for the accepted mode list and a later conformance assertion. Three demo tests also check the same `DemoCard` regions and presentation restrictions. `verify:examples` still consumes the isolation fixtures, and the executable Pagination runtime suite mounts a separate scenario.

## Goals / Non-Goals

### Goals

- Keep one assertion for each contract and one implementation of the common presentation check.
- Keep failures attributable to the relevant fixture.

### Scope

The starting scope is the three static suites and their shared assertion code.

## Decisions

- Keep the full four-mode assertion in the fixture test and remove the second three-mode loop in the catalogue conformance test. Keep that test's source and catalogue assertions.
- Parameterize the identical presentation assertions by fixture path and name. Keep per-component acceptance assertions with their tests. Choose a small shared helper or one table-driven test according to the existing test layout.
- Verify the static files directly and use `verify:examples` and the executable Pagination runtime test to confirm the separate coverage and behavior boundaries where applicable.

## Risks / Trade-offs

Removing a legacy-looking fixture can affect the coverage CLI or a documented browser consumer. Keep the fixture's distinct guarantees and consumers accounted for.

## Audit findings

- The three known matches share the region and native-element assertions. Keep the DataGrid accordion requirement and the independent RTL instance restriction for Pagination and DescriptionList as fixture-specific checks.
- The Pagination Product test reads a hard-coded emitted hash. Use the existing catalogue-based scenario reader to preserve exact selection of the same Product source.
- The pre-change run of the three static files and the Pagination runtime suite passed 17 tests. `npm run verify:examples` separately reported 159 available scenarios.
