# workspace-dependency-resolution Specification

## Purpose

Keeps the sample's direct Fluent provider import aligned with the provider used by Fluent UI components in the workspace and packaged consumer.

## Requirements

### Requirement: Sample uses one Fluent provider installation

The sample's direct `@fluentui/react-provider` import and the import from `@fluentui/react-components` SHALL resolve to the same installed provider package.

#### Scenario: The workspace is installed from its lockfile

- **WHEN** a contributor installs the workspace from a clean checkout
- **THEN** the sample and Fluent UI components resolve the same physical provider package and share the host Fluent contexts

#### Scenario: Package verification installs a fresh tarball consumer

- **WHEN** the standalone verifier installs the toolkit tarball in a consumer based on the sample
- **THEN** the consumer and Fluent UI components resolve the same physical provider package and share the consumer's Fluent contexts
