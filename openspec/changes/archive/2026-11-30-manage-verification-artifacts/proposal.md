# Proposal

## Why

Verification reports currently share `.docs/maintenance/` with historical records and heavyweight build output. In one retained package run, the runtime probe directory alone occupies about 910 MB, so clearing today's archive would give only temporary relief.

## What Changes

- Write automatic verification reports, logs, and applicable browser screenshots under the ignored `temp/verification/` tree by default. **BREAKING** for consumers that rely on the old implicit `.docs/maintenance/` paths. Explicit output overrides remain supported.
- Give each packaging verification run its own temporary workspace for heavyweight build artifacts. Publish compact reports through a manifest after copying the complete set. Provide independent opt-ins to retain the gate intermediates and the installed consumer with its ship outputs.
- Update CI artifact collection and the contributor procedures for the new locations, including the workflow that reuses a retained package consumer.
- Preserve the local historical archive through a reversible move outside the checkout after the new behavior is verified.

## Capabilities

### New Capabilities

- `verification-artifacts` — Controls where verification writes evidence, how package build intermediates are retained, and what diagnostics remain available after a run.

### Modified Capabilities

## Impact

- Package, import graph, bundle, localization, and browser verification scripts, their root npm entry points, and the verification workflow's report artifact.
- Contributor documentation sources and their generated pages, plus repository guidance on verification evidence.
- The package verification scenarios, assertions, and exit criteria continue to apply.
