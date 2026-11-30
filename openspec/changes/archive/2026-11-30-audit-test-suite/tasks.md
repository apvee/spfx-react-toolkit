# Tasks

## 1. Inventory

- [x] 1.1 Inventory root suites, helpers, fixtures and browser files in `.docs/test-suite-audit.md`. Reconcile the listed paths against the current `tests/` tree and record the conventions and tools in use.
- [x] 1.2 Trace entry points from root and workspace scripts, CI, verification commands and contributor guidance. Confirm that each inventory group names its callers or documented invocation and flags unresolved use, opt-ins and prerequisites.

## 2. Decisions and baseline

- [x] 2.1 Review each group for duplication, unique coverage or unused support files. Record a retain, consolidate, retire or investigate decision with the tested contract, execution boundary and surviving check where applicable.
- [x] 2.2 Capture a focused baseline for the first implementation change and record representative timing evidence for costly groups where available. Confirm that the report gives commands, environment, outcomes and unavailable checks.
- [x] 2.3 Assign findings to the existing five follow-up changes. Compare their scopes with the inventory and carry forward material findings and verification criteria before matching changes are applied.

## Workflow follow-up

- Verify and archive this audit. Apply, verify and archive each implementation change in the order listed in the design.
- After the last change, reconcile the inventory against the outcomes and record retained checks, confirmed reductions and any unresolved candidates.
