# Proposal

## Why

The Site and Tenant Key Value Store demos repeat cases for paging, retry, stale work and writes with an observed ETag. Keeping shared cases in one place will reduce drift while preserving coverage of both services.

## What Changes

- Parameterize cases with the same expected behavior across Site and Tenant demos.
- Keep each service's fixture setup, URL and scope expectations, and service-specific scenarios explicit.
- Preserve the hooks and service tests as separate coverage of public contracts.

## Capabilities

### New Capabilities

### Modified Capabilities

## Impact

- `tests/demo-site-key-value-store.test.cjs`, `tests/demo-tenant-key-value-store.test.cjs` and their existing demo harness.
- Site and Tenant scenarios remain independently identifiable in test output.
