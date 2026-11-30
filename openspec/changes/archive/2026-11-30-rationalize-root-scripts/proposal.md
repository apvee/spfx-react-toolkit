# Proposal

## Why

The root documentation verifier rebuilds a validated graph and model that it already used to render its outputs. The root verification tools also repeat build failure parsing, and one standalone script contains assertions that fit the ordinary Node suite.

## What Changes

- Reuse one validated documentation context inside `verify:public-docs`. Remove the unused `generatedArtifacts` alias in `documentation.cjs` and retire its test-only link checker after transferring the regression case to the canonical verifier.
- Use one parser for the identical nested build failure diagnostics in package and SPFx localization verification. Preserve both gates' exit behavior and evidence fields.
- Move the runtime store assertions into a root Node test. Keep `npm run verify:runtime-store` for focused runs and let `npm test` cover that check inside aggregate verification.
- **BREAKING** for direct callers of `node scripts/verification/verify-runtime-store.cjs`. Its supported invocation becomes `npm run verify:runtime-store`.

## Capabilities

### New Capabilities

### Modified Capabilities

## Impact

- Documentation tooling, package and localization verification, the root npm verification composition and their focused regression tests.
- Keep documented generation commands, generated outputs, diagnostic modes and verification artifact contracts.
