# Design

## Context

`npm test` expands `tests/*.test.cjs`. The library also has a workspace test script with explicit files. `npm run verify` adds workspace and repository checks, and `.github/workflows/verify.yml` separately runs generation, build and package commands. The contributor guide documents local browser and authenticated SharePoint procedures. The exploratory snapshot found 276 root suites, 453 fixture files and 33 browser tooling files. Refresh these counts at apply time.

## Goals / Non-Goals

### Goals

- Account for the whole test tree and the external checks that are relevant to its files.
- Give each later change verifiable acceptance criteria and an initial candidate list.

### Scope

The audit produces a point-in-time review record. Test and tooling edits belong to the five implementation changes.

## Decisions

1. Save a single internal report in `.docs/test-suite-audit.md`. Group files that share a contract or consumer, with enough detail to account for every path. Record automated, conditional and manual entry points. Check imports, spawned commands, filename globs, workflow invocations and documented procedures before treating a file as unused.
2. Record the covered regression, target and supporting command for each candidate. Document the surviving check for proven duplicates, shared setup for equivalent cases, and missing evidence for unresolved cases. Use `temp/verification/` for generated diagnostics under the existing artifact policy.
3. Establish focused baselines using the current checkout and pinned tools. Record command, environment, status and elapsed time where relevant. Reuse existing CI timing when comparable and explicitly note unavailable independent consumer or host prerequisites.
4. Apply, verify and archive the changes in the following order. Carry decision summaries into their planning artifacts so each handoff is reviewable from the checkout.

| Order | Change | First candidates |
| --- | --- | --- |
| 1 | `consolidate-demo-static-checks` | Pagination, DataGrid, DescriptionList |
| 2 | `consolidate-type-test-setup` | AutoSkeleton, Pagination, Form |
| 3 | `consolidate-key-value-store-demo-tests` | Site and Tenant demo scenarios |
| 4 | `rationalize-build-and-package-tests` | Lifecycle probes, copied builds and packed consumer |
| 5 | `rationalize-browser-tests` | Browser setup, shared fixtures and real-browser checks |

## Risks / Trade-offs

- A check can look redundant by name while exercising another artifact or execution boundary. Compare the actual failure and artifact.
- Static searches can miss CLI dispatch, glob consumers and manual procedures. Verify or record those paths as unresolved.
- File count, case count and runtime measure different outcomes. Report them separately when evaluating a change.
