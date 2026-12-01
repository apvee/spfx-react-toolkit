# Design

## Context

The effective ESLint configurations from both workspace source entry points load the SPFx, Promise, TypeScript and Rush Stack plugins. The lockfile lists `eslint-plugin-react-hooks` as a direct development dependency of the root and sample only. The sample's generated FormattedText example imports `@fluentui/react-provider` directly. The sample resolves `9.22.8`, and `@fluentui/react-components` requests `^9.22.21` and resolves its nested `9.22.21`. Both currently resolve the same React and Fluent contexts.

## Goals / Non-Goals

Reduce the installed ESLint toolset and use a single Fluent provider package in the sample and its isolated consumer. Use the existing SPFx, React 17, TypeScript and public library peer baseline.

## Decisions

1. **Keep the sample's direct provider declaration.** Its generated example uses that package directly. Pin the version already installed for `@fluentui/react-components` and refresh the root lockfile once for both manifest edits. Inspect the resolved graph for the exact provider version and unrelated version changes.
2. **Remove the unused plugin at both declaration sites.** Compare `eslint --print-config` for representative source files in both workspaces and run their lint checks from a fresh install.
3. **Verify resolution from both importers.** Extend the existing dependency identity test and tarball consumer identity check to compare real paths resolved from the sample or consumer and from the installed `@fluentui/react-components` package. Check the provider still uses the shared `@fluentui/react-shared-contexts` entry point.
4. **Exercise the clean install and both build boundaries.** Use `npm ci` in a clean repository copy so stale hoisted modules cannot satisfy imports. Run the operational workspace build, existing focused dependency and provider tests, and `verify:package`, which installs the freshly packed library into an independent sample-derived consumer.

## Risks / Trade-offs

- A manifest-only check can miss nested packages. Confirm exactly one locked provider path and then compare actual resolution paths after installation.
- The provider patch can affect host styling, theme or component identity. Exercise the established React 17 provider, native host and FormattedText tests alongside the SPFx build and tarball consumer checks.

## Migration Plan

Install the revised lockfile with `npm ci`. Revert the two manifest edits and their lockfile and verification changes together if the clean workspace or consumer checks uncover a regression.
