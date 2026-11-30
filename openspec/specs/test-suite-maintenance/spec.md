# test-suite-maintenance Specification

## Purpose

Makes repository test-suite reviews traceable and lets contributors simplify checks while preserving regression coverage.

## Requirements

### Requirement: Complete test-suite inventory

A test-suite review SHALL map the root test files, harnesses, fixtures and browser tooling to their roles, consumers and verification entry points.

#### Scenario: An entry runs automatically

- **WHEN** a file is executed by a root or workspace command, a verification script or CI
- **THEN** the inventory identifies the entry point, relevant conditions and contract exercised

#### Scenario: A file is a fixture, helper or manual check

- **WHEN** a file supports another check or is invoked separately
- **THEN** the inventory identifies its consumers or documented invocation and any required environment or opt-in
- **AND** it distinguishes a file with no confirmed consumer from a file whose use is still unresolved

### Requirement: Evidence for retaining or consolidating tests

The review SHALL record the decision and supporting evidence for each rationalization candidate. A check SHALL be removed as redundant only when a surviving check would detect the same regression at the same relevant boundary. A fixture or helper SHALL be retired only after its consumers have been accounted for.

#### Scenario: Two checks appear to overlap

- **WHEN** a candidate has a similar name, assertion or setup to another check
- **THEN** the review identifies the input, execution boundary, failure detected and surviving check before marking it redundant

#### Scenario: A check covers a distinct boundary

- **WHEN** checks exercise distinct contracts such as public types, source behavior, compiled samples, packed consumers or real-browser rendering
- **THEN** the review preserves separate evidence for the contracts and identifies any setup that can be shared

### Requirement: Independently verified changes

Each coherent group of test edits SHALL have its own OpenSpec change and verification evidence. The review SHALL identify which checks ran, their outcomes and any unavailable prerequisites. Performance claims SHALL use comparable timings for the affected commands.

#### Scenario: The review identifies work across groups

- **WHEN** the inventory is ready
- **THEN** it assigns findings to changes for demo static checks, type-test setup, Key Value Store demos, build and package tests, and browser checks
- **AND** the sequence starts with demo static checks and records the outcome of each change before the next change is applied

#### Scenario: A required environment is unavailable

- **WHEN** a browser, packed consumer or authenticated SharePoint environment needed for a check is unavailable
- **THEN** the evidence records the missing prerequisite and which result remains unverified
- **AND** local or simulated results are attributed to the boundary they actually exercised
