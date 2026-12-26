# AGENTS.md — embed-teams

Single source of truth for agents working on **abap2UI5 for Teams**: a
Microsoft Teams app (a personal tab and a configurable channel and chat tab)
that runs abap2UI5 apps in Teams with the real abap2UI5 UI5 frontend, follows
the Teams theme and hands the app the Teams context. `CLAUDE.md` next to this
file is a pointer at it, nothing more. README.md is the documentation for
admins and app developers; keep it in step with every change.

**Language:** English for all code, comments, docs, commit messages, PRs.

## What this repository is

A source repository (abap2UI5 CONVENTIONS §1), pulled into SAP systems with
abapGit, modelled on abap2UI5-addons/embed-excel. It holds:

- the **tab page** - TeamsJS, the system's UI5 and the abap2UI5 app embedded
  with `z2ui5.embed.Container` (`@abap2ui5/embed-control`) - and the **tab
  configuration page**, as the BSP application `Z2UI5_TM`;
- the **demo app** `Z2UI5_CL_TM_DEMO`;
- the **app package generator** (`npm run manifest`: manifest, icons, zip);
- the tests: Node tests and a Playwright smoke test against a stand-in for
  TeamsJS.

This is **stage 1** (the tab). Stage 2 - activity feed notifications from
ABAP through Microsoft Graph - is not here yet (README, "Next"); do not
start it inside a stage 1 change.

Three things are **not** here and must not be copied in:

- **TeamsJS.** The pages load it from Microsoft's CDN
  (`res.cdn.office.net`), pinned with its integrity hash; the npm package
  `@microsoft/teams-js` is a devDependency only so the tests can check the
  hash and run the real library. Never vendor it into `webapp/`.
- **The abap2UI5 frontend.** The embed control loads it from the system
  (`<endpoint>?z2ui5-bundle`); nothing here pins or vendors it.
- **The embed control's source.** `src/02` carries a copy of
  `@abap2ui5/embed-control` because a BSP has to - generated from
  `node_modules`, in the version `package-lock.json` names, never edited.

## Layout

| Path | |
|---|---|
| `webapp/` | The pages, the source of the BSP: `index.html` (the tab), `host.js` (the UI5 module that maps the theme and starts the app), `teams_init.js` (TeamsJS initialization and the theme map, shared by all pages), `logon.js` (the session check and the logon in a window - the same file in embed-excel), `auth.html` / `auth.js` (the logon page the window shows, plain DOM), `host.css`, `config.html` / `config.js` / `config.css` (the configuration page, plain DOM) |
| `src/01/` | `Z2UI5_CL_TM_DEMO`, the demo app |
| `src/02/` | **Generated**: the BSP `Z2UI5_TM` (pages, page directory, `UI5RepositoryPathMapping.xml`), its two ICF nodes, `package.devc.xml` - `npm run bsp` |
| `scripts/build-bsp.mjs` | `webapp/` + the embed control -> `src/02` (`npm run bsp`, `bsp:check`), or -> `dist/` (`npm run dist`) |
| `scripts/manifest.mjs` | The app package generator (`npm run manifest -- --host ...`): `manifest.json`, generated icons, the zip |
| `scripts/validate-manifest.mjs` | A written package against the published schema (`npm run manifest:validate`, online) |
| `test/*.test.mjs` | Node tests: the app package, the BSP format, the page rules, the TeamsJS pin, the theme map, `logon.js` (`npm test`) |
| `test/e2e/` | The Playwright smoke test: `server.mjs` (one origin like the system: the BSP as delivered, `@abap2ui5/node-runtime` with the demo, UI5 from npm), `teams-stub.js`, `tab.spec.mjs`, `build-backend.mjs` |
| `examples/approuter/` | Serving the pages without a BSP - documented, not tested |
| `site/` | The GitHub Pages site - the same files in every addon, only `site.json`, `index.md` and `guide.md`'s description are this repository's |
| `abaplint.jsonc`, `.github/abaplint/` | ABAP Standard (v750), ABAP Cloud, 7.02 |
| `abap2ui5lint.jsonc` | The abap2UI5 linter over `src/01` |
| `.github/scripts/rename.mjs`, `update-deps.mjs` | Shared files, the same bytes in every addon - never edited here |
| `.github/workflows/` | `ci.yaml`, `ci-702.yaml`, `bump-deps.yaml`, `deploy-pages.yaml`, `build-rename.yaml` (callers of the shared CI template), `check-teams.yaml`, `test-e2e.yaml` (see "Gates") |

## Rules for the pages (`webapp/`)

These break silently - in Teams, where no test of ours runs.
`test/bsp.test.mjs` holds most of them; keep it in step.

- **TeamsJS from Microsoft's CDN, pinned, with its integrity hash**, in the
  head of both pages, then `teams_init.js`, then the UI5 bootstrap
  (`index.html`) or `config.js` (`config.html`). The version in the URL, the
  `integrity` attribute and the `@microsoft/teams-js` pin in `package.json`
  move together - the test computes the hash from `node_modules`.
  `crossorigin="anonymous"` stays (the CDN answers with CORS).
- **`teams_init.js` calls `app.initialize( )` at once** and races it against
  a timeout: outside Teams the real TeamsJS rejects ("No Parent window
  found"); in a frame that is not Teams it never answers. Every other TeamsJS
  call waits for `window.z2ui5tm.ready`.
- **The theme map is `teams_init.js`'s**: `default` -> `sap_horizon`, `dark`
  -> `sap_horizon_dark`, `contrast` -> `sap_horizon_hcb`, anything else -> the
  default; the URL parameter `themes` names three others, each checked
  against a theme name pattern. `host.js` applies it with
  `sap/ui/core/Theming` where the core has it loaded (1.118+), else the
  core's `applyTheme( )` - never a module request UI5 1.71 cannot answer.
- **No inline script, no inline handler, no `eval`, no markup from strings.**
  The pages must run under a Content-Security-Policy without
  `'unsafe-inline'`; the smoke test serves them with the README's policy and
  fails on a CSP violation. Messages are `textContent`.
- **`data-sap-ui-frameOptions="allow"`.** Teams frames the page; what may
  frame it is the server's `frame-ancestors`, not UI5's.
- **UI5 1.71 is the floor** (abap2UI5's and the embed control's): no module,
  API or browser feature newer than what UI5 1.71 and the Teams webviews
  have. The smoke test runs on 1.71 and 1.136; UI5 1.71 shows the Quartz
  theme of the same kind for a Horizon one.
- **Same origin.** The tab page starts the app through the embed control
  with a path on its own origin; the configuration page saves only
  `index.html` next to itself as `contentUrl`. Never accept a URL from
  outside for the endpoint, a script or the tab. The `app` parameter is
  checked against an ABAP class name before anything starts.
- **The logon is `logon.js`'s, and the same in embed-excel.** The tab page
  asks the service for a session before the app starts (a `HEAD`, redirect
  manual); only a clear "logon" answer (401, a redirect, an HTML page) shows
  *Sign in* - anything else starts the app, so a system the probe misreads
  still runs. The window opens **in the click** (a later one is blocked),
  the Storage Access API is asked only in a frame and only after the window.
  The logon page is a path on this origin (`logon.path`), never a URL from
  outside; `auth.html` reports to Teams only what it probed itself. A
  change to `logon.js` or `test/logon.test.mjs` goes into both repositories.
- **The page decides nothing about the app.** It picks the class, hands over
  the URL parameters and the `teams_*` context values, sets the theme, and
  shows one plain-DOM message line when Teams or the app is not there.
  `teams_*` names are the page's: a URL parameter of that name is not handed
  on.
- **Context values are hints.** `teams_upn` and the rest come from the client;
  nothing here or in the demo may treat them as identity.
- **Page names: letters, digits, `_`, `.` and `/` only** (a hyphen fails the
  BSP import); **a source line over 255 characters** is refused by
  `build-bsp.mjs`.
- After any change to `webapp/` or a bump of `@abap2ui5/embed-control`:
  `npm run bsp` and commit `src/02` with it.

## Rules for the BSP (`src/02`)

- **Generated, never edited.** `npm run bsp:check` (CI) fails on any
  difference. The format is abapGit's serialization - the one abap2UI5's
  `tools/app2bsp` writes: pages padded to 255 characters, LF, no final
  newline, XML with a UTF-8 BOM, ICF file names `<name padded to 15><first 25
  hex of sha1(URL)>.sicf.xml`.
- **Text pages only.** No image or other binary goes into `webapp/` - the
  icons live in the app package.
- **The BSP's identity is `Z2UI5_TM`** (BSP, ICF nodes, the default `--path`
  of the generator, `BSP_PATH` of the test server). Renaming it touches all
  of them and the README. The namespace rename leaves it alone.

## Rules for the demo app (`src/01`)

- Built like any abap2UI5 app (abap2UI5 `docs/agents/building-apps.md`):
  `z2ui5_cl_ui5_view_builder` in the house chain layout (`npm run fmt:chains`),
  one IF chain of lifecycle checks.
- It reads the `teams_*` values from `client->get( )-t_comp_params` - what the
  host page handed over - not `get_start_param( )`, which asks the URL first
  (the linter's hint `start-param-by-hand` says otherwise; it is a hint).
- Lint-clean for ABAP Standard, ABAP Cloud and the 7.02 downport, and for the
  abap2UI5 linter at `failOn: warning`. Class names `^Z2UI5_CL_TM_`, within
  25 characters (the budget of abap2UI5's namespace rename).
- **No literal names a `z2ui5_` object** (`npm run rename` fails on one).
- An enum-typed property never gets an initial value from a binding - seed
  it in `model_init`.

## Rules for the app package

- **Manifest schema 1.30** (`MANIFEST_VERSION` in `scripts/manifest.mjs`): the
  newest one `@microsoft/app-manifest` carries, so `npm test` validates
  offline against Microsoft's copy. Move it only together with that package,
  and only to a version it carries.
- Every field the generator writes is in the README's field table - a new
  field goes there and into `test/manifest.test.mjs`.
- Every URL is https; the id is derived from host, path and app unless given,
  so writing a package again replaces the installed app.
- The icons are generated (no binary in git): `color.png` 192x192,
  `outline.png` 32x32 white on transparent - the test checks both.
- The zip is deterministic (fixed dates), the three files at its root.

## Gates

```bash
npm ci
npm run check        # lint, format:check, test, bsp:check, abaplint, abaplint:cloud, check:abap2ui5, rename
npm run e2e:build && npm run e2e
```

| Workflow (`name:`) | Does |
|---|---|
| `ci.yaml` (`ci`) | the ABAP part, from the shared CI template of abap2UI5-addons ([rap-runtime](https://github.com/abap2UI5-addons/rap-runtime/blob/main/.github/ci/README.md), pinned by commit, moved by `bump-deps`): abaplint Standard and Cloud, `npm run check:702`, the abap2UI5 linter (render off), the namespace rename |
| `build-rename.yaml` (`build-rename`) | template, manual: the renamed demo app pushed to `rename_<name>` - never commit to such a branch by hand |
| `check-teams.yaml` (`check-teams`) | ESLint, Prettier, `npm test`, `bsp:check`; a written app package against the published schema (`manifest:validate`, online) |
| `ci-702.yaml` (`ci-702`) | template: on every push to `main` `npm run auto_downport` writes the downported `702` branch, then the same run lints it - never commit to `702` by hand |
| `test-e2e.yaml` (`test-e2e`) | The Playwright smoke test, UI5 1.136 and 1.71 |
| `deploy-pages.yaml` (`deploy-pages`) | template: the site |

ci, check-teams and test-e2e run on pull requests, pushes to `main` and
weekly (the lint configs follow abap2UI5 `main` and `702`).

`npm run check` leaves out, as CONVENTIONS §3 asks to name:

- **the 7.02 lint** - `npm run check:702` (a scratch copy in `build/702`);
- **the online schema validation** - `npm run manifest:validate`; `npm test`
  validates offline;
- **the e2e test** - it needs a Chromium and the transpiled backend
  (`npm run e2e:build`, which fetches open-abap-core).

Pins, named as CONVENTIONS §4 asks: `@microsoft/teams-js` exact - it is the
version and hash the pages load from the CDN (`updateDeps.skip`, moved by
hand with `webapp/*.html`); `@microsoft/app-manifest` exact - its schema copy
is the offline gate (`updateDeps.skip`, moved with `MANIFEST_VERSION`);
`@abap2ui5/node-runtime` and `@abaplint/transpiler-cli` move together;
`@openui5/sap.m` 1.136 and `ui5-1.71-sap.m` are the two UI5 versions of the
smoke test; `@abap2ui5/embed-control` is exact, because its copy is committed
in `src/02`.

**What the gates cannot prove**: that Teams installs the package, the real
TeamsJS against a real Teams host, the configuration dialog in Teams, any
logon against a real system (the test server only plays one: a 401, a
redirect to an identity provider and back, cookies), the `frame-ancestors`
list. The README's "What is
tested" lists it; keep that list honest when something gets verified by hand.

## Namespace rename

As in embed-excel: `npm run rename` and the manual `build-rename` workflow
rename `src/01` (`Z2UI5_CL_TM_DEMO` -> `ZMYUI5_CL_TM_DEMO` /
`/CA2UI5/CL_TM_DEMO`); `src/02` is in `renameSkip` and stays `Z2UI5_TM`,
serving every installation through its URL parameters (`app`, `endpoint`).
abaplint could rename it (since 2.120.121), but not the defaults in the pages:
`host.js`, `config.js` and `auth.js` name `Z2UI5_CL_TM_DEMO` and
`/sap/bc/z2ui5`, and would have to derive them from their own address first.
Nothing outside `src/` is renamed.

## Conventions

- All text files are LF-only (`.gitattributes`); JavaScript, JSON and CSS are
  formatted with Prettier (`.prettierrc`); Markdown is not.
- Node 22 (`.nvmrc`), scripts are ESM `.mjs` in `scripts/`.
- Actions are pinned to a commit SHA with the version in a trailing comment;
  `bump-deps.yaml` moves them, with the npm dependencies, once a month in one
  pull request. Workflows ask for `contents: read` only - except the callers
  of the template that push (`ci-702`, `bump-deps`, `build-rename`) or carry
  a badge job (`ci`).
- `changelog.txt`: `unreleased` on top, one line per user-visible change.
- The ecosystem-wide rules live in abap2UI5's
  [CONVENTIONS.md](https://github.com/abap2UI5/abap2UI5/blob/main/.github/shared/CONVENTIONS.md).
