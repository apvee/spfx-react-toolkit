# Design

## Context

The Site and Tenant demo tests exercise the hooks and services through the existing executable-example harness. They share failed read, retry, paging, ETag and stale target cases. Tenant catalogue discovery and Site root/subsite targeting have different request contracts.

## Goals / Non-Goals

### Goals

Make the common behavior readable once and keep each store's result independently attributable.

### Scope

Keep cleanup within the two demo suites and their test support. The lower-level hook, service and production demo contracts are inputs.

## Decisions

- Reuse the existing stores harness. Supply only the varying selection, response protocol and target values to the common cases.
- Compare matching cases against audit results before migrating them. Preserve ordered paging, late failure without partial success, ETag request details, pending target invalidation and unmount checks for both variants.
- Keep root/subsite targeting in Site tests. Keep `SP_TenantSettings_Current` discovery, Tenant write denial and the numeric hook/service readback cases under Tenant coverage.

## Risks / Trade-offs

A generic test runner with numerous variant flags would make the scenarios harder to follow. Share plain cases and keep differing expectations next to the named store.

## Audit findings

The common cases include eight value formats, omitted versus explicit empty descriptions, and local validation before I/O, in addition to the request and lifecycle cases above. The existing mounted scenario harness also supports other store features and implementation selectors. Keep Tenant's extra discovery step before a held read and the separate executable-example tests of permission, consent, reset and write-ticket ownership.
