# Design

## Context

The package verifier already removes its temporary consumer by default. It also passes its persistent evidence directory to the bundle, runtime, mutation, and localization gates. Several of those gates emit compiled assets or raw statistics next to their reports. Separately, import graph and browser checks use the same legacy evidence tree as a default destination.

## Goals / Non-Goals

**Goals**

- Limit routine disk growth while preserving actionable failure diagnostics.
- Keep artifact paths consistent across CLI defaults, CI, and documented procedures.
- Preserve the existing package conformance contract and let contributors retain full diagnostics explicitly.

**Non-Goals**

- The scope covers output locations and lifecycle. Test consolidation and changes to the documentation generator belong to separate changes.

## Decisions

1. **Use the existing ignored `temp/` tree for generated evidence.** Change the legacy defaults to command-owned routes under `temp/verification/`. Keep the tree-shaking layout together so CI can collect import graph and packaging reports. Keep existing flags and environment overrides, including the browser evidence variables and `SPFX_PACKAGE_EVIDENCE`. A path-only move would still retain the heavy files.
2. **Give package verification separate report and working destinations.** Use a unique temporary work directory for compiled probes, raw statistics, and other heavyweight gate output. Reuse the gate code and preserve report content needed for conformance and troubleshooting. `SPFX_KEEP_PACKAGE_ARTIFACTS=1` retains that work directory and prints its location. `SPFX_KEEP_CONSUMER=1` independently retains the installed consumer and the ship bundle and solution package generated inside it. Contributors can use both flags to preserve both sets. Standalone diagnostic commands with explicit output paths retain their existing behavior.
3. **Publish the complete package report set through one atomic manifest update.** Preserve JSON assessments and useful logs, including a failure summary for errors before a gate writes its report. Copy the full report set into a fresh verifier-owned directory on the destination volume. Atomically replace `package-evidence.json` to point to that directory, then retire the previous set. A failure before replacement removes the unpublished set and leaves the prior manifest and reports intact. Readers resolve `reportDirectory` from the published manifest. Serialize publishers, keep unrelated files in explicit destinations intact, and clean the temporary build workspace in finalization. Include artifact availability in the reports.
4. **Update the consumers of the report paths together.** Keep `tree-shaking-contract-reports` collecting available JSON and logs even after a CI step fails. Update the documented `consumer-path.txt` lookup and the evidence guidance in `AGENTS.md` and owning editorial sources. Explicitly regenerate the public pages through the repository workflow.

## Risks / Trade-offs

- **A smaller report loses useful context.** Preserve gate identity, exit information, relevant stderr, checks, and existing provenance in the default report. Make raw assets and statistics available through diagnostic retention.
- **Repeated or failed runs can expose stale evidence.** Keep working directories isolated and publish the current run's reports as a set so a prior pass cannot be mistaken for a failing run.
- **Custom paths may contain unrelated files.** Scope deletion to directories created for the run and scope replacement to files owned by the verifier.
- **Historical records cannot all be regenerated.** Move the legacy directory to a unique location outside the checkout after validating the new paths. Keep the move reversible and report the backup destination.

## Migration Plan

1. Implement package artifact retention and preserve the existing verification and diagnostic entry points.
2. Relocate the remaining legacy output defaults, CI collection, and contributor instructions together.
3. Verify current-run reports, cleanup, diagnostic retention, and the absence of legacy writes. Regenerate and check the published documentation.
4. Move the local historical directory out of the checkout and confirm the archive is accessible. Record its new location before considering permanent deletion.
