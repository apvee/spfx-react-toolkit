# verification-artifacts Specification

## Purpose

Keeps the results of repository verification available for diagnosis while limiting the working files retained by routine runs.

## Requirements

### Requirement: Default verification evidence location

Repository verification commands that previously wrote to `.docs/maintenance/` SHALL use command-specific paths under `temp/verification/` by default. Existing explicit output overrides SHALL continue to select the destination for their command.

#### Scenario: Commands start with no local evidence

- **WHEN** a contributor runs a verification command with its default output settings and neither evidence directory exists
- **THEN** the command creates its output directory under `temp/verification/` and leaves `.docs/maintenance/` absent

#### Scenario: A contributor selects a diagnostic destination

- **WHEN** a contributor supplies an existing supported output override
- **THEN** the command places its report and applicable diagnostics in the selected destination

### Requirement: Package verification artifact retention

Package verification SHALL use an isolated workspace for per-run build intermediates. By default it SHALL clean up those intermediates on completion or handled failure and keep a bounded set of reports and logs. Diagnostic flags SHALL select which working files to retain.

#### Scenario: Consecutive default runs

- **WHEN** a contributor runs `npm run verify:package` twice with the same default destination
- **THEN** the destination contains the current reports and logs and has no retained probe bundles, raw compiler statistics, or build trees from either run

#### Scenario: A run fails during or before a package check

- **WHEN** package verification reports a failure and can write to its selected evidence destination
- **THEN** the command exits unsuccessfully and leaves the current failure report and available logs
- **AND** the default run removes its temporary build workspace

#### Scenario: Gate artifacts are retained

- **WHEN** a contributor sets `SPFX_KEEP_PACKAGE_ARTIFACTS=1` for a package run
- **THEN** the run preserves the available compiled probes, raw statistics, and other gate intermediates and identifies their location with its report

#### Scenario: A contributor keeps the consumer for follow-up

- **WHEN** package verification is run with `SPFX_KEEP_CONSUMER=1` and creates a consumer
- **THEN** the reported consumer path resolves to the retained consumer after the run
- **AND** the consumer retains the ship bundle and solution package when those checks generated them

#### Scenario: Both diagnostic flags are enabled

- **WHEN** a contributor sets both retention flags for a package run
- **THEN** the run retains the available gate intermediates and the consumer with its generated ship artifacts

### Requirement: Atomic package report publication

The verifier SHALL publish the report directory through a single atomic replacement of `package-evidence.json` after copying the complete set. Its `reportDirectory` SHALL identify the published set relative to the selected report root.

#### Scenario: An evidence write fails during publication

- **WHEN** a report copy or manifest replacement fails while publishing over an existing set
- **THEN** the verifier leaves the preceding manifest and its referenced reports intact
- **AND** it reports the publication failure and removes the unpublished set

### Requirement: CI collects current verification reports

The monorepo verification workflow SHALL upload the available import graph and packaging diagnostics from its current run, including when a verification step exits unsuccessfully.

#### Scenario: A verification step fails after producing diagnostics

- **WHEN** the CI verification job produces a report or log and a subsequent verification step fails
- **THEN** the report artifact collects the available current-run diagnostics from `temp/verification/`

### Requirement: Package verification contract

The package verifier SHALL apply the same verification scenarios, assertions, and exit criteria regardless of the selected artifact retention mode.

#### Scenario: A verification gate detects a regression

- **WHEN** a required verification gate fails in default or full diagnostic mode
- **THEN** the package verifier reports the gate failure and exits unsuccessfully
