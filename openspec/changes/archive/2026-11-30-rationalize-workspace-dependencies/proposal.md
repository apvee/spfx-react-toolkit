# Proposal

## Why

The root and sample declare an ESLint plugin absent from both effective lint configurations. The sample and `@fluentui/react-components` also resolve different copies of `@fluentui/react-provider`, even though the compatible version is already present in the lockfile.

## What Changes

- Remove `eslint-plugin-react-hooks` from the root and sample development dependencies and verify the effective lint configurations.
- Align the sample's direct `@fluentui/react-provider` pin with the locked `9.22.21` used by `@fluentui/react-components` and verify that both import paths resolve the same installed package.
- Update the workspace lockfile and validate a clean install, sample build and isolated tarball consumer.

## Capabilities

### New Capabilities

- `workspace-dependency-resolution` covers shared Fluent provider resolution for the sample and its isolated package verification consumer.

### Modified Capabilities

## Impact

- The root and sample manifests, the root lockfile, workspace lint, and the sample's Fluent provider and build verification.
- The published library manifest continues to own the public dependency and peer contract.
