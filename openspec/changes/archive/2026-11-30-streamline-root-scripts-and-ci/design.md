# Design

## Context

The sample resolves the library through its compiled `lib` entry. The CI job runs document reproducibility and isolated-network checks before `npm run build`, which compiles the library and produces the development bundle. `npm run verify` checks the built workspace. The current root `package:solution` route invokes `build:library` through `bundle:ship`. The standalone tarball verifier also builds the library before packing and installing it into its consumer.

## Goals / Non-Goals

Reuse the compiled library within the CI job to produce the sample solution. Keep standalone commands usable from a fresh checkout after installation. The existing public library release, generated artifact ownership and verification evidence policies apply.

## Decisions

1. **Use workspace commands for the sample ship path in CI.** After the existing build and verification steps, run `npm run bundle:ship --workspace @apvee/spfx-react-toolkit-test` followed by `npm run package:solution --workspace @apvee/spfx-react-toolkit-test`. Both use the same compiled `lib` already verified by the job. Scope the existing browser metadata advisory preload to these ship commands and check each command's log with the existing build output parser. A local ship bundle reproduced Gulp printing an inner failure for the locked browser metadata age advisories while npm exited successfully. The guarded commands log the advisories and treat real inner-build failures as failures. The root command remains the entry point when a caller needs the full compile, bundle and package sequence.
2. **Use `verify:package` as the independent tarball gate.** Leave its invocation after sample packaging so it rebuilds and tests the tarball consumer under its existing contract. Keep both artifact uploads and the diagnostic upload on failure.
3. **Remove two root entries.** Drop the private root `prepublishOnly` and the `verify:bundle-contract` wrapper. Point the lifecycle documentation at the public library hook. The documented bundle diagnostic command already calls `scripts/verification/verify-bundle-contract.cjs` with `--consumer-root` and its other supported options.
4. **Update the existing workflow contract test.** Check the order of the pre-build validation, build, verification, workspace ship bundle, workspace solution and standalone tarball check. Match the complete packaging commands so a call to the compiling root facade would fail the assertion. Continue covering the standalone root route in the existing executable examples build test.

## Risks / Trade-offs

- The workspace packaging commands require compiled library outputs. The shared job orders build and verification before ship bundling and packages the solution only after bundling succeeds.
- Workflow checks can pass while local packaging fails. Execute the sample ship and packaging commands on the compiled workspace and inspect the resulting `.sppkg`. Report local execution separately from the Linux workflow and record observed timings only for comparable runs.

## Migration Plan

Workspace automation uses the explicit CI steps. Contributors using the removed bundle alias can call the documented Node command with the same arguments. Release checks run through the library workspace hook. The change can be reverted as a unit if the hosted job exposes a packaging regression.
