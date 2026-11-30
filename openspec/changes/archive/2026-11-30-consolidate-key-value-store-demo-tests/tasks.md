# Tasks

## 1. Shared store demo cases

- [x] 1.1 Match common Site and Tenant cases by scenario and assertion. Record expected case names and keep the differences in target, discovery and request protocol visible in the fixtures.
- [x] 1.2 Share the verified common cases through the existing harness and run `node --test tests/demo-site-key-value-store.test.cjs tests/demo-tenant-key-value-store.test.cjs`. Confirm failures, paging, ETags, pending work and teardown remain verified for both variants.
- [x] 1.3 Check the same run for Site root/subsite targeting and Tenant discovery, write denial and numeric readback. Confirm variant-specific cases and results remain identifiable.

## Workflow follow-up

- Verify and archive this change before applying `rationalize-build-and-package-tests`.
