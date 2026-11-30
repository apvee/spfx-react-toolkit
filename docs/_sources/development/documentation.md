# Maintain the documentation

Edit the source that owns a fact, then reconstruct and verify its public documentation. Source JSDoc owns API behavior and examples; editorial Markdown owns integration decisions, procedures and evidence.

[Documentation home](../INDEX.md) · [Development index](INDEX.md)

## Markdown formatting

Write each prose paragraph on a single source line and let the editor or renderer wrap it visually. Keep each list item's prose on one line, with separate lines for nested items or blocks. Preserve the line breaks required by code blocks, tables, headings and intentional Markdown hard breaks.

## Content ownership

| Content | Maintained source | Automatic output |
| --- | --- | --- |
| Product introduction and minimal example | Root `README.md` | Package `README.md` with repository links rebased; packaged LICENSE stays local |
| API purpose, behavior, requirements, selection guidance and complete examples | Owning public TypeScript JSDoc | `docs/api/**/*.md` and semantic API catalog |
| Home orientation | `docs/_sources/INDEX.md` | `docs/INDEX.md` with discovered navigation |
| Installation, first integration and provider choice | `docs/_sources/getting-started/**/*.md` | Matching `docs/getting-started/**/*.md` routes |
| Task-oriented choice, integration, migration and measurement reasoning | `docs/_sources/guides/**/*.md` | Matching `docs/guides/**/*.md` routes |
| Contributor setup, verification and authoring procedures | `docs/_sources/development/**/*.md` | Matching `docs/development/**/*.md` routes |
| Essential authenticated host checklist | `docs/_sources/development/sharepoint-validation/INDEX.md` | `docs/development/sharepoint-validation/INDEX.md` |
| Executable scenario modules and lazy catalog in the private sample | Owning JSDoc `@scenario` blocks | `components/generated/jsdoc-examples/*.tsx` and `catalogue.ts` |
| LLM discovery | Source metadata, discovered routes and package metadata | Root `llms.txt` |
| Internal maintenance notes and reviews | Local `.docs/` | None. Documentation generation excludes these files. |
| Verification reports, logs and screenshots | Verification commands and documented manual checks | Local `temp/verification/` |

Keep reusable test inputs in versioned `tests/fixtures/`, never local evidence. Public guides must remain useful without ignored files. Generated files carry an ownership marker and are not edited manually. A page containing human prose remains generated when that prose comes from an editorial source. The package README is generated from the root README, not maintained independently.

The CLI generates the complete public API/editorial snapshot from these owners. Update the source and regenerate the complete set; do not overwrite individual generated pages or remove unique content before its source ownership and link parity are verified.

## Source JSDoc contract

Document every public API and associated top-level public type with its purpose, observable behavior and a concrete valid example. Document every public input/member, required versus optional values, verified omission behavior and defaults, return values, callbacks/events, async ownership, errors, dependencies/providers and limitations. Identify inherited peer contracts and toolkit-specific differences. A source symbol list, a successful typecheck or a short replacement example does not preserve a unique integration recipe.

Distinguish **property absence** from **an explicitly supplied `undefined`** whenever runtime code checks own-property presence. An optional or `never` TypeScript spelling is not evidence of omission behavior. Verify discriminated branches independently: a shared member name or another branch's fallback does not establish its default. Add `@defaultValue` only for a confirmed applicable default and explain branch-specific behavior in the owning member/branch documentation. Preserve required legacy/peer `null` contracts with their reason; new absence state uses `undefined`.

Use standard TSDoc tags for `@param`, `@typeParam`, `@returns`, `@throws`, `@defaultValue`, `@deprecated`, `@example` and `@see`. Explain whether callbacks are notifications or awaited work, who catches rejections, which operations change pending/error state, and what cleanup or cancellation actually occurs. Do not infer runtime guarantees from types alone. Parameter tags describe the actual originating signature, including overload-specific inputs. Callable aliases and re-export bindings can have their own source documentation; preserve those local differences.

Use **one real `@remarks` block per comment**, with meaningful internal headings. The pinned parser keeps one remarks block; appending another can discard earlier content. Source-file namespaces use the owning module's prose. Runtime/type name overlap gets a visible ` (type)` heading on the type, preserving the runtime anchor. Generic documentation distinguishes lexical source-declaration parameters from current instantiated parameters; do not invent missing current generics to satisfy a template.

The only project-specific tags are:

- `@useWhen`: concrete conditions for choosing a directly consumer-selected control, hook, provider, helper or factory. Associated props, compound parts and returned methods share that context unless they present an independent choice.
- `@avoidWhen`: a real limitation or unsuitable use, with its reason and an existing alternative when useful. Omit it when no specific contraindication exists; omission is not universal suitability. Keep hard incompatibilities in requirements/limits too.
- `@docPage`: optional local route relative to `docs/api/`, without extension, query, fragment, absolute prefix or traversal. For example, `@docPage controls/pagination`. The default is the owning module path relative to `src/` with `.ts`/`.tsx` replaced by `.md`. Re-export-only barrels do not create a second owner. Conflicting assignments fail.
- Use `@scenario` for repeatable executable demos owned by the API source. The generated API reference shows `@example` blocks. A guide may include a scenario explicitly by title.

These tags are defined in the library's [TSDoc configuration](../../../packages/spfx-react-toolkit/tsdoc.json). There are no capability IDs, alias lists, guide registries or global example IDs.

## API authoring template

This complete example shows the source shape for an input-only helper. Verify its thresholds against the implementation when changing the contract. Keep detailed parameter/default constraints on their actual owners.

````typescript
/**
 * Classifies an explicit container width without measuring the DOM.
 * @useWhen
 * Convert an already measured width to the toolkit container category.
 * @avoidWhen
 * Use the container measurement hook when the React component must observe a host element.
 * @param containerWidth - Required width in pixels; categories use exclusive upper thresholds.
 * @returns The corresponding container category.
 * @example Classify an explicit width
 * ```ts
 * import { getSPFxContainerSize } from '@apvee/spfx-react-toolkit';
 * const category = getSPFxContainerSize(720); // large
 * ```
 * @docPage helpers/container
 */
````

Examples in actual API source must be complete and meaningful, with legal public imports, explicit dependencies and valid hook placement: call hooks unconditionally at the top level of React components or custom hooks, never at module scope, conditionally or inside arbitrary callbacks. They are typechecked from source with real project peers and no hidden declarations. TypeScript-only shape examples may illustrate composition without claiming they are mounted demonstrations. Interaction recipes must return observable UI and connect their actions. A React or native DOM event does not observe a returned Promise: catch rejecting actions inside the handler even when the hook also publishes error state, and render the relevant result/failure. Gate requests on the documented readiness/loading state; readiness can change before invocation, so a disabled button does not replace the catch. Keep initialization errors separate from request errors, and preserve fallback-returning operations rather than implying every failure rejects. Await application saves where the workflow depends on completion. Do not use undeclared application globals, `any`, assertions or private imports to make an example pass. Preserve unique late-placeholder, cleanup, CRUD, draft or migration sequences instead of replacing them with smaller examples.

Every public capability still requires the [AGENTS.md](../../../AGENTS.md) JSDoc, public Markdown and working test-web-part scenario deliverables. Generated reference satisfies the API Markdown portion; a new task explanation belongs in an editorial source. Update the owning executable examples when the capability changes; the generated explorer and derived coverage follow those source contracts. Report whether the sample scenario actually ran. Documentation-only migration does not invent a new runtime scenario or tenant result.

## Executable example authoring

Author an executable demo in the owning API's JSDoc with `@scenario`, a nonempty locally unique title and exactly one `tsx` block. Export a named synchronous `Demo` and literal `demo`. `Demo` returns `React.ReactElement` and mounts without required props. A missing export or a scenario written under `@example` produces an error with source provenance. Both kinds of snippets are typechecked. Import public package entry points and documented peers. Discovery reads literal AST metadata without importing or executing the snippet. Historical compatibility imports must be exact versioned package exports whose every top-level export resolves to a clean public symbol or its namespace descendants. The same source checker resolves them to canonical source. These compatibility paths preserve the existing set of advertised API bindings, owners and routes.

The metadata requires `host: 'none' | 'webPart' | 'applicationCustomizer'`, `kind: 'snapshot' | 'read' | 'write'`, `contentPlacement: 'subject' | 'configuration'` and a nonempty `observe` sentence describing an observable outcome. `observe` appears as **What to observe:**, not as a generated test assertion. Use `subject` for the visible control and `configuration` for hook/service results. Classify actual external effects truthfully; a host requirement does not authorize a query during selection. Keep external reads/writes behind explicit commands, publish loading/results/errors, and invalidate obsolete completions when inputs change, on reset and on unmount. Distinguish initialization from business requests.

An optional `render?: (regions: DemoRegions) => React.ReactElement` preserves the existing sample presentation. Define `DemoRegions` locally with optional `controls`, `commands`, `status`, `diagnostics` and `children`, each `React.ReactNode`. The same scenario owns its state/actions once and calls the supplied renderer, or a complete standalone fallback in controls → commands → status → children → diagnostics order. The sample maps those regions to its real DemoCard; a copied example remains usable with its documented peers/providers.

Optional `resetRevision?: number` defaults to zero. Treat a later revision change as an explicit request to restore the source-owned baseline and invalidate pending work. Its first mount value is not a reset request. Reset retains the mounted component and original callback references; switching scenarios unmounts the former component and runs its cleanup. Do not register callbacks or mutate the host during render.

The bounded optional `hostAdapter: 'webPartShell'` requires `host: 'webPart'` and `contentPlacement: 'configuration'`. Its optional `shell?: DemoShellPort` uses only public types: `presentation: Required<Pick<WebPartShellProps<IWebPartShellProperties>, 'appearance' | 'size' | 'titlePosition' | 'padding'>>` intersected with optional `Pick<WebPartShellProps<IWebPartShellProperties>, 'surface' | 'dir' | 'strings' | 'titleEditorStrings' | 'action'>`, and `updatePresentation(patch: Partial<DemoShellPort['presentation']>): void`. The original four-field subset remains valid. Absent patch keys preserve the current option; explicit `undefined` releases an override. Surface omission uses native auto detection; direction omission inherits Host; dictionary omission restores native resources. An omitted action override uses the sample's generic native action. Explicit consumer props retain precedence, and port readback reports that effective policy. Source-owned module-level action components must capture no scenario state or controller: configured presentation may remain after scenario departure and native body remount, while the actual header/provider owns action mounting and cleanup. Mount and selection perform no installation writes; configuration Reset explicitly clears overrides. This is a private sample adapter, not a public library API. Configure the sample's actual outer Shell; never create a nested Shell or duplicate provider/renderer. Without the port or initialized provider, show the host prerequisite; call operational hooks unconditionally in a child mounted only after prerequisites exist. This adapter does not imply native Property Pane or extension support: those require explicit contracts before migration.

The bounded native `hostAdapter: 'propertyPane'` uses a separate optional structural port, manual actual Edit/Close and source-key property-domain proof. The sample connects one instance-owned native adapter; follow [native executable authoring and the external failure boundary](native-executable-scenarios.md) before adding or activating a native case.

For complete source-owned scenarios, inspect [WebPartShell](../../../packages/spfx-react-toolkit/src/controls/web-part-shell/web-part-shell.tsx), [Pagination](../../../packages/spfx-react-toolkit/src/controls/pagination/pagination.tsx), [useStableCallback](../../../packages/spfx-react-toolkit/src/hooks/useStableCallback.ts) and [useSPFxPnPList](../../../packages/spfx-react-toolkit/src/hooks/useSPFxPnPList.ts). Include a specific scenario through the exact symbol, section and title selector below to reuse the validated executable body.

Scenario identity is canonical owner plus local title, hashed with full SHA-256 for its generated path. Line movement and import aliases do not change identity; renaming a title does. Version generated modules and `catalogue.ts` with their source edits.

Each scenario has an executable `<id>.tsx` from its `@scenario` and a lazy `<id>.source.ts` whose sole `code: string` export preserves the first `@example` on the same owner in JSDoc order. The owner must provide that public example. The catalogue records both source locations. The explorer loads the example only when **Example code** opens and uses the same text for **Copy code**. Source text preserves the authored whitespace, Unicode and quotes inside the fence. The explorer renders it as escaped text. Keep both generated files and their provenance and liveness checks together.

Groups, features, labels, scenario counts and lazy references derive from the canonical model; never maintain a second navigator inventory. The sample explorer has independently expandable family groups, feature selection in the sidebar and scenario/reset/observation in the center. A closed active group identifies the selection and preserves the mounted content. At narrow container widths a grouped **Feature** select replaces the sidebar; **Scenario** stays central. Native Select roots and select slots must both fit the container.

The source section is a sibling of the demo, outside configuration and diagnostics. It starts closed per selected scenario, retains a successful load across collapse/reopen and ordinary Reset, and copies complete text through the containing document’s Clipboard API. Copy success follows the completed write; unavailable/denied copy keeps manual selection available. A failed source load requires explicit **Retry**, which does not bypass host/bundler restrictions. Selection unmounts source state and suppresses late feedback; the existing subtle/Card Shell body remount also restores closed/idle source state. Preserve this boundary rather than lifting auxiliary state above Shell. Source actions must preserve subject identity, pending work and native/business request counts.

Explorer selection, each feature's last selected scenario, open groups and reset revision live above the real Shell. A subtle ↔ Card transition can genuinely remount child content while preserving navigation; Card-to-Card, size, title position and visibility changes retain children according to the Shell contract. Use the actual Read/Edit mode. Configuration reset restores title only in Edit; retention/remount cases preserve persisted title. Do not move focus merely because a title was already hidden on mount; focus handling applies to an actual visible-to-hidden transition.

The explorer now uses only the canonical generated catalogue. A private metadata selector filters entries before both initial selection and navigation/availability counts: WebPart accepts `none` and `webPart`; the native Top consumer accepts only `applicationCustomizer` with `applicationCustomizerTop`. Empty features/groups are omitted; an empty view reports no available scenario. The dispatcher also rejects an entry for the wrong actual adapter before invoking its lazy loader. Availability and owner associations remain distinct from executed behavior; a four-provider diagnostic never mounts the selected provider.

The bounded native `hostAdapter: 'applicationCustomizerTop'` requires `host: 'applicationCustomizer'` and `contentPlacement: 'configuration'`. Its only source input is optional `applicationCustomizerTop?: { readonly placeholder: 'Top' }`. This readonly prerequisite conveys no native instance, DOM, context, subscription, disposer or write operation. Without it, `Demo` displays a safe prerequisite before operational child hooks. The child verifies the actual provider kind is `AppCustomizer` before reading instance/page/properties. The native class owns Top creation, late-placeholder retries, captured-root cleanup and terminal disposal; the private adapter mounts one matching provider using that actual initialized class instance, projects its theme/direction and owns generated navigation. It mounts no Shell. The observation preserves `properties?.testMessage ?? 'No message'`: missing/nullish messages use the fallback and an empty string remains empty. Stateless Reset writes nothing and does not dispose the native host. These private tooling contracts do not extend public `HostKind` or establish Field Customizer/Command Set native execution.

## Editorial discovery and navigation

The resolver discovers `docs/_sources/INDEX.md` and recursively discovers Markdown under `docs/_sources/getting-started`, `docs/_sources/guides` and `docs/_sources/development`. Removing `/_sources` determines each public route. Start every source with an H1 and a useful introductory paragraph **before breadcrumbs**; those provide title and discovery summary. There is no required frontmatter, ID, manifest or per-guide registration. New focused guides must contain a real reader task rather than a symbol list.

Do not author `_sources/api`: API pages arise from the graph and local route tags. Development procedures and the essential authenticated host checklist are maintained in editorial sources and published as generated output. Every public Markdown page under `docs/` outside `_sources/` is generated; root README remains manually authored. The home adds ordinary navigation from discovered pages and links the API, development and SharePoint validation indices. Keep its authored content to orientation and a curated integration sequence; do not maintain another complete guide/capability/import catalog.

Use `{@link PublicName}` or `{@link package-specifier#PublicName | Label}` to reference a real public binding. Ambiguous short names fail. Relative Markdown links resolve from their **source location**, then rebase to the public destination; links between editorial sources resolve to their derived public routes. Public links must never expose `_sources` or `.docs`. Fenced, indented and inline literals remain unchanged.

## Editorial inclusion syntax

Use only the implemented finite inclusions outside literal code:

```markdown
<!-- toolkit:include symbol="PublicName" section="selection" -->
<!-- toolkit:include symbol="PublicName" section="example" -->
<!-- toolkit:include symbol="PublicName" section="example" title="Exact source title" -->
<!-- toolkit:include symbol="PublicName" section="scenario" title="Exact scenario title" -->
<!-- toolkit:include inventory="localization.resources" -->
```

`selection` renders normalized use and avoidance guidance. `example` requires one unique local example or the exact title of a local source-owned example. `scenario` requires the exact local scenario title. Example and scenario titles are resolved separately. The available include sections are selection, example and scenario.

The sole inventory variant reads [localization/resources.json](../../../packages/spfx-react-toolkit/localization/resources.json), schema version 1, and renders resource IDs/package-relative paths sorted by ID. It is mutually exclusive with `symbol`, `section` and `title`. Do not copy a manual resource table or introduce a second inventory language. Unknown/duplicate attributes, missing/ambiguous references, recursive inclusions and executable expressions fail. Ordinary HTML comments remain literal.

## Deterministic reconstruction and commands

The pure pipeline reads versioned package exports, tsconfig, TypeScript source/JSDoc, parser/URL constants, editorial sources and real package/localization metadata. It constructs one canonical graph and normalized contracts, validates all contracts and examples, renders API/catalog/README/editorial/LLM artifacts in memory, resolves provenance-aware links and checks every local public target/fragment before publication. It never rebuilds content from old generated pages, `lib`, ignored evidence or caches.

Identical source, configuration, lockfile and toolchain must produce the same paths and UTF-8/LF bytes, with one final newline for documents and authored blank lines preserved in extracted executable snippets. Generation uses no network, AI, clock, Git branch/HEAD/remotes or implicit environment values. Write versus check changes mutation policy, never content. Missing expected outputs are created; expected document routes may replace old unmarked content. Collisions, unsafe paths and source/link errors fail before writing, and unrelated unowned files are not adopted or removed. Only recognized generated outputs may be removed as orphans; unowned strangers remain protected. Retiring an obsolete unmarked page requires explicit reviewed migration deletion, never a broader orphan-deletion rule.

After authoring JSDoc, API or editorial sources, align both output families explicitly:

```bash
npm run generated:sync
# Review and version the source/output diff together.
npm run generated:check
# Run the build/tests appropriate to the change.
```

`generated:sync` invokes `node scripts/docs/generated.cjs`; `generated:check` adds exactly `--check`. The unified command builds one canonical context, validates the complete source-example set once, renders docs and executable modules/catalog in memory, and preflights both destination policies before any writes. It accepts no other flags and ignores `TOOLKIT_DOCS_MODE` and `TOOLKIT_EXAMPLES_MODE`. Both families are checked for missing, changed and owned orphan outputs without changing bytes, mtimes or directories. The script locates the repository from its own file, independently of the caller's working directory.

The policies stay separate: documentation can replace an expected historical unmarked page, but executable output never replaces a manual file at an expected destination. Invalid canonical contracts, executable contracts, links or either policy preflight prevent changes to both families. Filesystem failures during application may leave earlier replacements applied; cross-family rollback is not promised. Source snippets retain authored blank lines after their marker; document formatting retains its one-final-newline rule.

The targeted commands remain available: `docs:generate`/`docs:check` call `scripts/docs/documentation.cjs`, and `examples:generate`/`examples:check` call `scripts/docs/executable-examples.cjs`. Only these targeted CLIs honor their respective `TOOLKIT_DOCS_MODE`/`TOOLKIT_EXAMPLES_MODE` values (`write` by default or `check`); unknown modes fail, and `--check` selects checking after validating the mode. The ordinary workflow uses the unified command instead of chaining these CLIs and repeating analysis.

The library build checks localization inventory, compiles TypeScript and emits AMD resources. Its compiler filters `@scenario` blocks from the in-memory source used for emission. The published JavaScript and declarations retain `@example` and the remaining JSDoc, with source maps pointing to the original files. The app consumes the compiled library and versioned generated modules and catalog. A complete checkout builds without generation. Root and workspace build, serve, bundle, packaging and pack commands use the existing generated files. A missing or invalid generated module produces the normal app compiler error. CI performs the explicit read-only generated check before build. Successful compilation and generated freshness are separate proofs. After library changes, sync affected generated files, rebuild the library and restart an active app serve.

Sync/check retain the cost of complete canonical analysis, while executable scenarios also add app compilation/bundling inputs even with lazy imports. Measure sync/check and library/app builds separately on the same environment; no fixed time or saving is promised. No command here authorizes publication, deployment, push or merge.

For scoped pipeline verification:

```bash
node --test tests/documentation-*.test.cjs tests/public-style-docs.test.cjs tests/form-docs.test.cjs tests/data-grid-docs.test.cjs tests/demo-groups.test.cjs
git diff --check
```

Both unified modes validate the **full unfiltered canonical model**, every source example and the final virtual public link set before comparing or writing. `verify:public-docs` uses the same graph and ArtifactSet without writing, retaining physical source-JSDoc, member-coverage and supported-import checks. Missing-member/import/JSDoc negative tests remain regression checks. Follow the [verification scope](verification.md#verification-scope) for additional gates. Run `npm run verify:docs-reproducibility` to prove cold reconstruction. The verifier creates two ordinary temporary input mirrors with the maintained development sources but without Git metadata, local evidence, compiled output, generated documents or the generated executable directory, and executes their copied engine scripts. Only installed package realpaths admitted by lockfile v3 are shared; workspace links and unlocked nested packages are rejected. It compares the complete path set, SHA-256 per file and a length-framed aggregate digest separately for documentation and executable families and for their union, covering virtual artifacts, actual written bytes and the current checkout outputs. Fresh Node processes vary both locales (`C`, `it_IT.UTF-8`), both timezones (`UTC`, `Europe/Rome`), discovery order, caller directory and input mtimes. The deleted-output phase removes the entire public development directory, verifies that its maintained sources remain byte-identical, and reconstructs every expected development path and byte. The same rebuild removes injected owned documentation and executable orphans and preserves manual strangers with their bytes and mtimes. Source mutation changes public JSDoc and the maintained development index, then converts and edits a copied executable source example, requiring the owning document and executable family to change. Source-escape probes remain separate.

Generation children preload the versioned offline guard, which rejects fetch, Node network APIs and child/worker launches. Deliberate negative probes establish that the guard is active. This checks engine dependencies; it is not a security sandbox for hostile code. Linux CI additionally requires `sudo` and `unshare`, captures the exact `setup-node` executable in `DOCS_NODE_BIN`, and fails when network-namespace capability is unavailable. It runs both an actual socket probe requiring `ENETUNREACH` and the canonical CLI in the same isolated network namespace:

```bash
sudo -n unshare --net -- sh -eu -c '
  "$1" tests/fixtures/documentation/reproducibility/network-namespace-probe.cjs
  exec "$1" scripts/docs/generated.cjs --check
' docs-offline "$DOCS_NODE_BIN"
```

For a future clean checkout, run `npm ci --no-audit --no-fund`, `npm run generated:check`, `npm run build`, `npm run verify:docs-reproducibility` and the Linux namespace commands above. Installation may use the network; generation does not require it. Do not clean/reset an active user checkout. Report executed platforms separately: configuring Linux CI does not establish a Linux pass, and local macOS proof does not exercise Linux namespaces. These checks establish generated artifact byte identity, not universal SPFx bundle/tarball identity or authenticated SharePoint behavior.

## Moves and current links

Preserve public routes and useful natural headings where practical. When content moves, repair actual current incoming links in source JSDoc, editorial sources and root README to the meaningful new heading or canonical symbol. Rebase links from the original source. Do not maintain synthetic compatibility IDs, stale historical menus or a second route map.

Remove an old output only when every unique fact, complete recipe and evidence paragraph has real versioned ownership and final links pass. Local parity ledgers are review evidence, never generator inputs. Package/import/saved-data compatibility is separate from documentation anchors. Link/type checks do not execute examples, verify remote URLs, establish accessibility or prove authenticated SharePoint behavior; report those limits explicitly.
