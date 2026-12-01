# Tasks

## 1. Manifest and lockfile

- [x] 1.1 Remove `eslint-plugin-react-hooks` from the root and sample dev dependencies and set the sample's direct `@fluentui/react-provider` dependency to `9.22.21`. Compare manifest sections against the baseline to confirm the intended declaration edits.
- [x] 1.2 Refresh `package-lock.json` for both edits. Confirm that the ESLint plugin is absent, that the provider has one locked entry at `9.22.21`, and that any other lockfile changes follow from the two dependency edits.

## 2. Clean workspace verification

- [x] 2.1 Install in a clean repository copy with `npm ci`. Compare effective `eslint --print-config` results for the same representative library and sample files before and after the change. Run `npm run lint`, `npm run generated:check` and `npm run build` in the clean install.
- [x] 2.2 Extend the current dependency identity test to compare the provider and shared-contexts real paths resolved through the sample and `@fluentui/react-components`. Run `tests/dependency-upgrade.test.cjs`, `tests/app-root-id-isolation.test.cjs` and `tests/formatted-text.test.cjs` against the fresh build.

## 3. Isolated tarball verification

- [x] 3.1 Extend the existing provider identity check in `verify:package` to compare the provider real path through the consumer and `@fluentui/react-components`. Run `npm run verify:package` and inspect the consumer identity, typecheck, lint and SPFx ship packaging evidence.

## Verification evidence

- The new identity assertion failed against the original installation because the sample and Fluent UI resolved different physical provider entries. It passed after alignment in both the fresh copy and the synchronized checkout.
- The parsed lockfile comparison accounted for exactly the requested manifest changes, removal of the unused ESLint plugin and promotion of the existing locked provider version. `npm ls @fluentui/react-provider --all` confirmed a single deduplicated `9.22.21` installation in the checkout.
- `npm ci` passed in the clean copy. Effective ESLint configurations matched after normalizing checkout paths. `npm run lint`, `npm run generated:check` and `npm run build` passed. The focused dependency, host isolation and FormattedText suites passed 17 tests. The package artifact lifecycle suite passed 16 tests.
- `npm run verify:package` passed for a fresh tarball consumer. The published evidence confirms one provider entry and shared Fluent contexts, 105 bundle variants, 54 runtime probes, 11 mutation checks, and successful localization, typecheck, lint, SPFx ship bundle and solution packaging.
