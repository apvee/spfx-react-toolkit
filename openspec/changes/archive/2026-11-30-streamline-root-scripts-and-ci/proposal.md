# Proposal

## Why

The verification workflow already compiles the library before running its checks. It compiles the library again when it packages the sample through the standalone root command. Two root scripts also expose entry points whose intended workflows live in the public library workspace and the documented bundle diagnostic CLI.

## What Changes

- Reuse the library build from the verification job for the sample's ship bundle and solution packaging. Keep both the development build and the independent tarball verification in the job.
- **BREAKING** for direct callers of `npm run verify:bundle-contract`. Use the documented `node scripts/verification/verify-bundle-contract.cjs --consumer-root <path>` command with the existing diagnostic options.
- **BREAKING** for direct callers of `npm run prepublishOnly` from the private root. The release guard belongs to the public library workspace.

## Capabilities

### New Capabilities

- `ci-build-and-packaging` defines the reuse of verified workspace outputs for the sample solution and the independent tarball verification boundary.

### Modified Capabilities

## Impact

- Root `package.json`, `.github/workflows/verify.yml`, the existing build workflow contract test, and the development documentation for the publishing guard.
- Local root build, serve, ship, package and verification commands retain their current sequencing. Dependency versions, the lockfile and published package contracts are outside this change.
