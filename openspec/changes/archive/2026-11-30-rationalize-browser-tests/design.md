# Design

## Context

The browser tree contains builds, checks, serving and helpers. Pagination and DescriptionList have dedicated checkers for isolated source and compiled fixtures. The demo presentation checker also exercises the sample and includes real browser layout and zoom checks. Root tests cover parts of the server, harness and runtime teardown.

## Goals / Non-Goals

### Goals

Account for every browser invocation and simplify duplicated setup or assertions where target and behavior match.

### Scope

Include the Node tests and docs that consume the touched browser tooling. Use authenticated SharePoint validation as a separate evidence boundary.

## Decisions

- Start the detailed review with the Pagination, DescriptionList and demo presentation checkers. Record which browser checks they each own, how they build or find the fixture, and their report outputs.
- Reuse established `fixture-server.cjs` and `browser-runtime.cjs` helpers where their lifecycle semantics match. Keep explicit differences in browser executable, mode, permissions, report routing and cleanup.
- Compare actions and expected results by source or compiled target, browser settings and actual assertion. Preserve unique layout, focus, RTL, zoom and request checks even if scenario names overlap.
- Verify affected helper tests and an actual browser invocation for changed browser behavior. Record unavailable checks with the required prerequisite.

## Risks / Trade-offs

Consolidated browser setup can leak storage, listeners or pending requests across scenarios. Retain the required isolation and teardown checks.

## Audit findings

- The dedicated Pagination and DescriptionList runners duplicate finite fixture serving, launch, page construction and diagnostic listeners. Their viewports, feature assertions and diagnostic filtering remain explicit. They write complete reports after both boundaries pass. The presentation runner owns independent fixtures, zoom and partial report behavior.
- A cached external Playwright module launched the local Chrome successfully. Run source and compiled builders with matching flags, one feature at a time because they reuse output directories. SharePoint acceptance still requires a deployed authenticated sample.
