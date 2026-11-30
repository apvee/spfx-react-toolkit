# Design

## Context

AutoSkeleton, Pagination and Form use `ts.createProgram` and `getPreEmitDiagnostics` with common compiler options. Pagination and Form explicitly include the native-resource declaration. AutoSkeleton has a different root set.

## Goals / Non-Goals

### Goals

Share compiler setup while retaining isolated fixtures, diagnostics and failure attribution.

### Scope

Use the repository's existing TypeScript and Node test entry points. Keep any later attempt to batch compiler programs subject to measured benefit and proof of fixture isolation.

## Decisions

- Pass each suite's exact compiler roots to a test-only helper and create a program per suite. Keep ambient declarations and meaningful options explicit where they differ.
- Start with the three known matches. Extend within this change only if the inventory proves an equivalent compiler contract and supported inputs.
- Validate a diagnostic failure and a negative type assertion with a disposable probe when needed. Use the affected type suites to verify existing positive and negative contracts.

## Risks / Trade-offs

One broad compiler program can leak declaration context between suites. Separate root sets retain the original type environment.

## Audit findings

The AST-based comparison found 26 calls with the same compiler options. Besides the initial three, exact matches include the standalone cards, slots, grid, description list, editor, picker, formatted text, groups, relative time, Stage, state message and Shell suites, plus embedded Form and PnP Search cases. Migrate equivalent callers while keeping the original root order and diagnostics. The Form dependency probe obtains its compiler and diagnostic directory from `FORM_DEPENDENCY_PROBE_ROOT`; preserve that setup. Other intentional variants include explicit ambient type packages, omitted JSX and declaration emission.
