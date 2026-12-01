# ci-build-and-packaging Specification

## Purpose

Ensures the sample solution uses the library build from workspace verification while the published package is tested in an isolated consumer.

## Requirements

### Requirement: Sample solution reuses the verified library build

The monorepo verification job SHALL build the library before the sample development build and use that compiled library to produce the sample ship bundle and solution after repository verification succeeds.

#### Scenario: Repository verification succeeds

- **WHEN** the job completes its pre-build checks, development build and repository verification
- **THEN** the sample ship bundle consumes the compiled library from that build and the solution packages the ship bundle

#### Scenario: Repository verification fails

- **WHEN** repository verification exits unsuccessfully
- **THEN** the job stops before ship bundling and sample solution packaging

#### Scenario: The ship bundler reports an inner failure

- **WHEN** the ship bundler reports a build failure while the npm command returns a successful status
- **THEN** the job treats bundling as failed and stops before sample solution packaging

### Requirement: Tarball verification uses an isolated consumer

The monorepo verification job SHALL verify the packaged library in a fresh consumer through the standalone package verification command.

#### Scenario: The workspace sample solution is ready

- **WHEN** the job finishes packaging the workspace sample solution
- **THEN** package verification builds and packs the library, installs the resulting tarball into an isolated consumer and runs its consumer checks
