# Tasks

## 1. Browser entry points and overlap

- [x] 1.1 Cross-check documented commands, targets, prerequisites and fixture/helper consumers in `tests/browser/`. Confirm the inventory covers source fixtures, compiled samples and standalone checks, including the dedicated Pagination and DescriptionList runners and the demo presentation checker.
- [x] 1.2 Compare shared launch, serve and cleanup paths and suspected duplicated scenarios. Record the actual result asserted, environment and surviving path for each candidate.

## 2. Browser consolidation and verification

- [x] 2.1 Reuse existing browser helpers or consolidate equivalent checks where the comparison supports it. Run the affected harness, server and runtime tests and verify scenario isolation, teardown and report routing.
- [x] 2.2 Run each affected browser check against its documented target and inspect its report or observable result. Identify any missing real-browser or authenticated SharePoint prerequisite and the check it blocks.
- [x] 2.3 Reconcile the suite review with the five implementation changes. Confirm the final report names the retained coverage, reductions, timings where measured and any unresolved candidates.

## Workflow follow-up

- Verify and archive this change when the browser review is complete.
