# Tasks

## 1. Retire the unused fixture

- [x] 1.1 Recheck consumers of `tests/fixtures/sx-types.ts` in the current checkout, remove that file, and confirm the test tree diff for this change contains only the intended deletion.
- [x] 1.2 Run `node --test tests/sx-catalog.test.cjs tests/sx-descriptors.test.cjs tests/sx-full-ui-measurement.test.cjs` and confirm all 36 baseline cases pass. Run `node node_modules/typescript/bin/tsc --noEmit --strict --skipLibCheck --target es2020 --module esnext --moduleResolution node tests/fixtures/sx-package-public.ts tests/fixtures/sx-package-deep.ts` and confirm both fixtures compile. Check that the package verifier still selects both files.

## Verification result

The scoped Node run passed 36 of 36 cases after the deletion. Both retained fixtures compiled locally, and source inspection confirmed that the installed-consumer verifier still selects both. The installed-consumer gate was outside this scoped run.
