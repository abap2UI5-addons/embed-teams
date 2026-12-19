# Teams App

[![CI](https://img.shields.io/github/actions/workflow/status/abap2UI5-addons/embed-teams/ci.yaml?branch=main&label=CI)](https://github.com/abap2UI5-addons/embed-teams/actions/workflows/ci.yaml)
[![ABAP 7.02](https://img.shields.io/github/actions/workflow/status/abap2UI5-addons/embed-teams/ci-702.yaml?branch=main&label=ABAP%207.02)](https://github.com/abap2UI5-addons/embed-teams/actions/workflows/ci-702.yaml)

**abap2UI5 apps in Microsoft Teams**: a Teams app that shows an
[abap2UI5](https://github.com/abap2UI5/abap2UI5) app as a tab - the real
abap2UI5 UI5 frontend, served by your SAP system - as a personal app and as a
tab in a channel or a chat. The UI5 theme follows the Teams theme, and the app
gets the Teams context as startup parameters. The app stays an ABAP class;
the Teams app is an app package, one small host page, a configuration page
and nothing else.

This is a **source repository** (abap2UI5 CONVENTIONS §1): you edit here, CI
checks every change. It holds the pages as a BSP application to pull with
abapGit, a demo app, the app package generator and the tests.

> Part of [abap2UI5-addons](https://github.com/abap2UI5-addons) - addons and apps for [abap2UI5](https://github.com/abap2UI5/abap2UI5), installed with [abapGit](https://abapgit.org). Documentation: [abap2ui5-addons.github.io/embed-teams](https://abap2ui5-addons.github.io/embed-teams/).

> **Status: proof of concept.** CI proves the host page against a stand-in
> for TeamsJS; nobody has run it in a real Teams tenant yet - see
> [What is tested](#what-is-tested). This is stage 1: the tab, with a logon
> in a window of Teams. Notifications from ABAP are [next](#next).

- [How it works](#how-it-works)
- [Requirements](#requirements)
- [Installation](#installation)
- [The manifest](#the-manifest)
- [Deploy to users](#deploy-to-users)
- [Authentication](#authentication)
- [Content-Security-Policy](#content-security-policy)
- [Without a BSP](#without-a-bsp)
- [Usage](#usage)
- [Limitations](#limitations)
- [What is tested](#what-is-tested)
- [Next](#next)
- [Development](#development)
- [Privacy](#privacy)
- [Terms of use](#terms-of-use)
- [Contributing](#contributing)

## How it works

```
Teams ── tab (an iframe in Teams on the web and on the desktop, a webview on mobile)
          │
          │ https://<sap-host>/sap/bc/ui5_ui5/sap/z2ui5_tm/index.html?app=Z2UI5_CL_TM_DEMO
          ▼
        host page (BSP Z2UI5_TM, this repository)
          ├─ TeamsJS              from Microsoft's CDN, pinned, with its integrity hash
          │    app.initialize( ), app.getContext( ), registerOnThemeChangeHandler( )
          ├─ UI5                  the system's own (resources/), theme from the Teams theme
          └─ z2ui5.embed.Container  (@abap2ui5/embed-control)
                │  GET  /sap/bc/z2ui5?z2ui5-bundle   the abap2UI5 frontend
                │  POST /sap/bc/z2ui5                the roundtrips
                ▼
              the abap2UI5 app - gets teams_host, teams_theme, teams_locale, ... as startup parameters
```

A Teams tab is a web page that loads TeamsJS and calls
`microsoftTeams.app.initialize( )`; Teams shows it in an iframe. abap2UI5's
own page (`/sap/bc/z2ui5`) neither loads foreign scripts nor lets itself be
framed (`frameOptions` trusted). So the Teams app brings its own page: it
loads TeamsJS, initializes it, boots UI5 with `frameOptions` allow, and embeds
the abap2UI5 component with the
[embed control](https://github.com/abap2UI5-addons/embed-ui5-control) in
**embedded mode** (the app leaves the URL alone).

- **Theme.** The page asks Teams for its context and sets the UI5 theme
  before the app starts: `default` -> `sap_horizon`, `dark` ->
  `sap_horizon_dark`, `contrast` -> `sap_horizon_hcb` (any other value, such
  as `glass`, -> the default one). When the user switches the Teams theme,
  the page switches UI5 along, live. On a system below UI5 1.102 (no
  Horizon), write the manifest with
  `--themes sap_fiori_3,sap_fiori_3_dark,sap_fiori_3_hcb`.
- **The app.** The URL parameter `app` names the ABAP class, as on
  embed-excel's host page; the personal tab takes it from the manifest
  (`--app`), a channel or chat tab from its configuration page, where the
  user types the class name when adding the tab (`config.html`, saved with
  `pages.config.setConfig( )`).
- **The context.** The app gets what `app.getContext( )` reported as startup
  parameters ([Usage](#usage)).

**The pages and the abap2UI5 service share one origin.** abap2UI5 refuses a
POST from another origin (its CSRF check), and the embed control refuses to
load the frontend from another origin. That is why the pages are a BSP of the
same system - or, without BSPs, served by an approuter or a reverse proxy that
puts both under one host ([Without a BSP](#without-a-bsp)).

## Requirements

- **abap2UI5 1.145.0 or later** - the embed control loads the frontend with
  `?z2ui5-bundle`, which that release brought.
- **UI5 1.71 or later** on the system (the floor of abap2UI5 and of the embed
  control). The Horizon themes need UI5 1.102 or later; below that, write the
  manifest with `--themes sap_fiori_3,sap_fiori_3_dark,sap_fiori_3_hcb` (UI5
  1.71 also falls back to those by itself).
- **HTTPS** with a certificate the users' devices trust, and **the SAP host
  reachable from the users' devices** - the tab is loaded by Teams on the
  user's device, not by a Microsoft server. A host only inside the company
  network works on devices inside it (or on VPN); Teams on a phone outside
  it shows an error.
- **A logon that reaches the Teams iframe** - read
  [Authentication](#authentication) before you roll it out: a SAML redirect
  does not work inside the iframe, so the tab signs in in a window of Teams.
- **Teams**: the new Teams on Windows and Mac, Teams on the web, Teams on iOS
  and Android - every client that runs TeamsJS 2.x. Custom apps have to be
  allowed in your tenant ([Deploy to users](#deploy-to-users)).
- For `npm run manifest`: Node.js 22 and `npm ci` in a clone of this
  repository.

## Installation

1. **Pull this repository with abapGit** into a package of its own (for
   example `$Z2UI5_TM`, or a transportable `Z2UI5_TM`), on the system that
   runs abap2UI5 - branch `main`, or on NetWeaver 7.02 - 7.40 the branch
   `702`, downported automatically from `main` on every push. It brings
   - `Z2UI5_CL_TM_DEMO` - the demo app (`src/01`),
   - the BSP application `Z2UI5_TM` - the tab page, the configuration page,
     the logon page and the embed control (`src/02`, generated - see [Development](#development)),
   - the ICF nodes `/sap/bc/ui5_ui5/sap/z2ui5_tm` and `/sap/bc/bsp/sap/z2ui5_tm`.
2. **SICF**: check that `/sap/bc/ui5_ui5/sap/z2ui5_tm` is active - and read
   [Authentication](#authentication) for its logon settings: the same as
   abap2UI5's `/sap/bc/z2ui5` where that logon works in an iframe, none
   where it is a redirect.
3. **Try it in a browser** first:
   `https://<sap-host>/sap/bc/ui5_ui5/sap/z2ui5_tm/index.html?app=Z2UI5_CL_TM_DEMO`
   shows the demo with a line "Not running in Microsoft Teams" - the page is
   the tab's page and works outside Teams as a plain embedding.
   `.../config.html?app=Z2UI5_CL_TM_DEMO` shows the configuration form and
   the tab page it would save as a link.
4. **Set the headers** that let Teams frame the pages
   ([Content-Security-Policy](#content-security-policy)).
5. **Write the app package** ([below](#the-manifest)) and
   [deploy it](#deploy-to-users).

**ABAP Cloud** (SAP BTP, ABAP environment; S/4HANA Cloud public edition) has
no BSP applications: pull only `src/01` there and serve the pages
[without a BSP](#without-a-bsp).

**A renamed abap2UI5.** To run a second copy next to the original in the same
system, rename it the way abap2UI5 itself is renamed: run the workflow
**build-rename** (Actions → build-rename → Run workflow) with the name your
abap2UI5 installation was renamed to - e.g. `ZMYUI5` or `/CA2UI5/`. It pushes
the branch `rename_<name>`, in which the demo app and every reference to
abap2UI5 carry that name (`ZMYUI5_CL_TM_DEMO`); pull it with abapGit. The
branch does not hold the BSP: `Z2UI5_TM` is not renamed and stays the one host
page of the system, from `main` - write the app package with
`--app ZMYUI5_CL_TM_DEMO --endpoint <the service of the renamed abap2UI5, e.g. /sap/bc/zmyui5>`.

## The manifest

A Teams app is a zip of `manifest.json` and two icons, the **app package**.
`npm run manifest` writes it for one SAP system:

```bash
npm ci
npm run manifest -- --host https://my.sap.example \
  --app Z2UI5_CL_TM_DEMO --client 100 --out appPackage
```

writes `appPackage/manifest.json`, `appPackage/color.png`,
`appPackage/outline.png` and **`appPackage.zip`** - the file to upload
(`--out -` prints `manifest.json` only).

| Option | |
|---|---|
| `--host` | The system as the users' devices reach it: https, origin only (required) |
| `--path` | The tab page (default `/sap/bc/ui5_ui5/sap/z2ui5_tm/index.html`); the configuration page is `config.html` next to it |
| `--app` | The abap2UI5 app of the personal tab, and the one the configuration page suggests (default `Z2UI5_CL_TM_DEMO`) |
| `--client`, `--language` | `sap-client`, `sap-language` for both pages |
| `--themes` | The UI5 themes for Teams' default, dark and contrast theme, comma-separated (default `sap_horizon,sap_horizon_dark,sap_horizon_hcb`) |
| `--endpoint` | The abap2UI5 service when it is not `/sap/bc/z2ui5` |
| `--logon` | The logon page when it is not `auth.html` next to the tab page: the copy behind the SAP logon, e.g. `/sap/bc/bsp/sap/z2ui5_tm/auth.html` - [Authentication](#authentication) |
| `--param name=value` | A startup parameter for the app (`client->get( )-t_comp_params`); repeatable. `app`, `endpoint`, `themes`, `logon`, `name` and `teams_*` are taken |
| `--valid-domain` | One more domain the tab may navigate to (`validDomains`; `idp.example`, `*.example.com`); repeatable |
| `--entra-app-id` | The Microsoft Entra app for single sign-on (`webApplicationInfo`) - [Authentication](#authentication) |
| `--entra-resource` | Its Application ID URI (default `api://<host>/<entra-app-id>`) |
| `--id` | The Teams app id. Default: derived from host, path and app, so writing the package again keeps it |
| `--version` | `1.0.0` by default - raise it with every change to an uploaded package |
| `--name`, `--full-name`, `--description`, `--full-description`, `--tab-name`, `--developer`, `--website-url`, `--privacy-url`, `--terms-url`, `--accent-color` | What users and admins see - set the URLs to your organisation's pages |
| `--color-icon`, `--outline-icon` | Your own icons instead of the generated ones: a 192x192 PNG, and a 32x32 PNG in white on transparent |

**The fields it writes.** Manifest schema **1.30**: the newest version that
Microsoft's manifest library `@microsoft/app-manifest` (the validator of the
Teams Toolkit) carries, so `npm test` validates every package offline against
Microsoft's own copy of the schema. Microsoft has published 1.31 since; the
package uses nothing newer than 1.13, which every Teams client and TeamsJS 2.x
take (1.13 is also the floor for Outlook and the Microsoft 365 app).

| Field | Value | Why |
|---|---|---|
| `$schema`, `manifestVersion` | the 1.30 schema, `"1.30"` | see above |
| `version` | `--version` | Teams updates an installed app only when it grows |
| `id` | `--id`, or derived | the app's identity in the tenant: the same id replaces, a new one adds a second app |
| `developer.name`, `.websiteUrl`, `.privacyUrl`, `.termsOfUseUrl` | `--developer`, `--website-url`, `--privacy-url`, `--terms-url` | required; shown in the app details. The defaults point at this repository ([Privacy](#privacy), [Terms of use](#terms-of-use)) - replace them for production |
| `name.short`, `name.full` | `--name` (30), `--full-name` (100) | the app's name in Teams |
| `description.short`, `.full` | `--description` (80), `--full-description` (4000) | the app details |
| `icons.color`, `icons.outline` | `color.png` 192x192, `outline.png` 32x32 | in the zip next to `manifest.json`; generated (a tab pictogram) unless `--color-icon` / `--outline-icon` |
| `accentColor` | `--accent-color` (default `#0A6ED1`) | the background behind the outline icon |
| `staticTabs[0]` | `entityId` `z2ui5`, `name` `--tab-name`, `contentUrl` and `websiteUrl` the tab page with `app` and the parameters, `scopes` `personal` | the personal app: one tab with the `--app` app |
| `configurableTabs[0]` | `configurationUrl` `config.html` with the same parameters, `canUpdateConfiguration` true, `scopes` `team` and `groupChat`, `context` `channelTab`, `privateChatTab`, `meetingChatTab` | the tab users add to a channel or a chat; Teams allows one configurable tab per app |
| `validDomains` | the host of `--host` (with its port), plus `--valid-domain` | the domains the tab's pages may load and navigate to; the configuration URL must be on one |
| `webApplicationInfo` | `id` `--entra-app-id`, `resource` `--entra-resource` | only with `--entra-app-id`: what `authentication.getAuthToken( )` asks a token for |
| `showLoadingIndicator` | `false` | the page shows itself at once - with `true`, Teams waits for `app.notifySuccess( )`, which the page does not call |

**Validation.** `npm test` validates generated packages offline against the
1.30 schema of `@microsoft/app-manifest`, reads the zip back and checks the
icons (sizes, the outline icon white on transparent). CI writes a package and
validates it against the published schema at developer.microsoft.com
(`npm run manifest:validate -- appPackage`, online). Neither is the
validation of the Teams Developer Portal or the Teams admin center, which
check more (e.g. that the URLs answer) - not run by CI.

## Deploy to users

- **Teams admin center** (production): *Teams apps > Manage apps > Upload new
  app*, choose `appPackage.zip`. Then allow it for the users who should have
  it - *Teams apps > Permission policies* (or the org-wide app settings) must
  allow custom apps, and a *Setup policy* can pin the personal app for them.
  A new version is uploaded the same way (*Manage apps*, the app, *Upload
  file*), with a higher `--version`.
- **Sideload** (for a test, if your tenant allows users to upload custom
  apps): in Teams, *Apps > Manage your apps > Upload an app > Upload a custom
  app*, choose `appPackage.zip`.
- **Teams Developer Portal** (`dev.teams.microsoft.com`): *Apps > Import app*
  takes the zip as well and runs Microsoft's validation on it.

After the install the app shows up in the app bar (the personal tab) and in
*+ Add a tab* of channels and chats (the configurable tab).

## Authentication

The tab is the SAP system's page inside Teams: whatever logon the ICF node
asks for happens **inside an iframe of the Teams client** (Teams on the web,
the new Teams on the desktop) or a webview (mobile). Two things that do not
matter in a browser tab decide here:

1. **No SAML redirect.** A SAML 2.0 logon sends the iframe to the identity
   provider, and identity providers refuse to be framed - Microsoft Entra ID
   (`login.microsoftonline.com`) sends `X-Frame-Options: DENY`, so the tab
   stays blank. Listing the IdP in `validDomains` does not change that.
2. **Third-party cookies.** In the iframe the SAP session cookies
   (`MYSAPSSO2`, `SAP_SESSIONID_<SID>_<client>`, `sap-usercontext`) belong to
   another site than Teams. They need `SameSite=None; Secure` (check the SAP
   Notes on SameSite cookie handling for your kernel), and a browser that
   blocks or partitions third-party cookies (Safari, Chrome with tracking
   protection) may still drop them.

**What the tab does about it.** Before the app starts, the tab page asks
the abap2UI5 service whether it has a session (a `HEAD`, which runs no app).
With a session the app starts as before. Without one - `401`, a redirect or
a logon page as the answer - it shows **Sign in** instead of the app and
opens the **logon page** `auth.html` in a top-level window of Teams
(`microsoftTeams.authentication.authenticate( )`), where SAML, Kerberos or a
password logon work as in a browser. When the window is gone the page asks
the service again and starts the app.

For that the two pages need different logon settings in SICF:

- **The tab page without a logon**, so that it can show the button at all:
  the node `/sap/bc/ui5_ui5/sap/z2ui5_tm` with a technical user in its
  *Logon Data* (a user without authorizations - the pages are static files).
  Check that the node issues no logon ticket for that user.
- **The logon page behind the logon**: the BSP has a second node,
  `/sap/bc/bsp/sap/z2ui5_tm`, which serves the same pages. Give it the logon
  of abap2UI5's `/sap/bc/z2ui5` and write the package with
  `--logon /sap/bc/bsp/sap/z2ui5_tm/auth.html`. Opened in the window, the
  system shows its logon first and `auth.html` after it; the page tells
  Teams (`authentication.notifySuccess( )`), and the window closes by
  itself.
- **The abap2UI5 service** keeps its logon.

Without `--logon` the window shows `auth.html` next to the tab page. Where
that copy is not behind a logon, it says so and offers the abap2UI5 service
itself as the logon: the user signs in there and closes the window by hand.
It works with no second node, but is one step more for the user.

**The session has to reach the iframe.** The window sets the SAP session
cookies as first-party cookies; the iframe reads them as third-party
cookies (point 2). So they need `SameSite=None; Secure` and **must not be
`Partitioned`** - a partitioned cookie of the window is not the iframe's.
Where the browser keeps third-party cookies from the iframe anyway (Safari,
Teams on a Mac or an iPhone), the page asks for them with the Storage Access
API after the logon: one more click on **Continue**, and the browser may
show a prompt of its own. Where neither helps, the tab keeps showing
*Sign in*.

Nothing changes where the tab page is behind a logon that works in the
iframe and the cookies arrive: the service answers the first question, and
no button is shown.

**Not built: Entra ID single sign-on through TeamsJS.** The page would call
`microsoftTeams.authentication.getAuthToken( )` and get an Entra ID token
for the user without any prompt or window. It needs an Entra app
registration with the Application ID URI `api://<sap-host>/<client id>`, a
scope `access_as_user` and the Teams clients pre-authorized
(`1fec8e78-bce4-4aaf-ab1b-5451cc387264` desktop and mobile,
`5e3ce6c0-2b1f-4285-8d4b-75ee78787346` web), the package written with
`--entra-app-id <client id>` (`webApplicationInfo`), and **an SAP system
that accepts the token** - an Entra ID token is not an SAP logon: it has
to be exchanged (OAuth 2.0 on-behalf-of for a SAML assertion the system
trusts, then the system's OAuth 2.0 SAML bearer grant), or something in
front of the system (SAP Web Dispatcher, an approuter, a reverse proxy)
has to take it. The page would then send the resulting token with its
requests to the abap2UI5 service - which the abap2UI5 frontend cannot do
yet.

Either way **the SAP host must be reachable from the user's device and listed
in `validDomains`** (the generator lists `--host`, which covers the logon
page, the first page of the window); whether an identity provider the
window is sent to needs `--valid-domain` as well is not verified. Logons that do not redirect -
X.509 client certificates, Kerberos/SPNEGO on domain-joined Windows - may work
in the iframe as they are; **not verified**.

`teams_upn` and every other context value the app gets come from the
client: a hint for display, never proof of who the user is (TeamsJS says the
same). The SAP logon decides who runs the app.

## Content-Security-Policy

The BSP sends no Content-Security-Policy of its own. Recommended for the
pages (`/sap/bc/ui5_ui5/sap/z2ui5_tm/`):

```
default-src 'self';
script-src 'self' https://res.cdn.office.net;
style-src 'self' 'unsafe-inline';
img-src 'self' data:;
font-src 'self' data:;
connect-src 'self' https://res.cdn.office.net;
frame-ancestors 'self' https://teams.microsoft.com https://*.teams.microsoft.com https://teams.cloud.microsoft https://*.teams.cloud.microsoft
```

- `res.cdn.office.net` in `script-src`: TeamsJS
  (`https://res.cdn.office.net/teams-js/2.59.0/js/MicrosoftTeams.min.js`,
  loaded with its integrity hash, `crossorigin="anonymous"`).
- `res.cdn.office.net` in `connect-src`: TeamsJS fetches the list of hosts
  it takes messages from (`/teams-js/validDomains/json/validDomains.json`) -
  found by the smoke test with the real TeamsJS. Without it TeamsJS falls back
  to the list it carries, and the browser reports a CSP violation.
- `frame-ancestors`: the Teams clients on the web and the desktop. Personal
  apps of manifest 1.13 or later also show in Outlook and the Microsoft 365
  app, which frame the page from their own hosts (`outlook.office.com`,
  `*.cloud.microsoft`, `*.microsoft365.com`, ...): add those to offer it
  there. TeamsJS's `validDomains.json` above is Microsoft's list of every
  host. **Check it in your tenant** (browser devtools, the frame chain of the
  tab) - Microsoft does not publish a fixed list for tab iframes.
- The pages have **no inline script and no inline handler** (CI checks it), so
  `script-src` needs no `'unsafe-inline'`.
- `'unsafe-eval'`: UI5 1.71 needs it (the embed control says so for its
  hosts); a current UI5 does not.
- UI5 from a CDN instead of the system: add its origin to `script-src`,
  `style-src`, `font-src` and `img-src` and change the bootstrap `src` in
  `webapp/index.html`.

The CI smoke test serves the pages with this policy (plus `'unsafe-eval'`
for UI5 from source files). Also: **no `X-Frame-Options`** on these pages -
`DENY` or `SAMEORIGIN` blank the tab.

**Setting headers on the system.** One way is an ICM rewrite rule
(profile parameter `icm/HTTP/mod_<n>` with a rule file; the SAP Web
Dispatcher understands the same), for example:

```
# icm/HTTP/mod_0 = PREFIX=/sap/bc/ui5_ui5/sap/z2ui5_tm/, FILE=$(DIR_PROFILE)/z2ui5_tm_headers.txt
SetResponseHeader Content-Security-Policy "default-src 'self'; script-src 'self' https://res.cdn.office.net; style-src 'self' 'unsafe-inline'; img-src 'self' data:; font-src 'self' data:; connect-src 'self' https://res.cdn.office.net; frame-ancestors 'self' https://teams.microsoft.com https://*.teams.microsoft.com https://teams.cloud.microsoft https://*.teams.cloud.microsoft"
RemoveResponseHeader X-Frame-Options
```

Adapt it to your release (check the ICM documentation for the modification
file syntax) and test it in a browser before Teams - an example, not
something this repository could verify.

## Without a BSP

Where the system has no BSPs (SAP BTP, ABAP environment), or the landscape
puts an SAP approuter or a reverse proxy in front anyway, that server can
serve the pages **on the same origin** as the abap2UI5 service:

- `npm run dist` writes the pages with the embed control to `dist/`.
- `examples/approuter/` has an `xs-app.json` that serves `dist/`, routes
  `/sap/bc/z2ui5` to the system and `resources/` to UI5 - see its README,
  also for the logon window.
- Write the app package for that origin and path:
  `npm run manifest -- --host https://<approuter> --path /index.html`
  (plus `--endpoint` when the service has another path).

Documented, not tested by CI.

## Usage

Any abap2UI5 app runs in the tab - start it with `--app` (personal tab) or
type its class name when adding a channel or chat tab. The host page hands
the app these startup parameters - what `app.getContext( )` reported, empty
outside Teams:

| Parameter | From the context | Example |
|---|---|---|
| `teams_host` | `app.host.name` | `Teams`, `Outlook`, `Office` |
| `teams_client` | `app.host.clientType` | `desktop`, `web`, `android`, `ios` |
| `teams_theme` | `app.theme` | `default`, `dark`, `contrast` |
| `teams_locale` | `app.locale` | `en-us` |
| `teams_frame` | `page.frameContext` | `content` |
| `teams_page` | `page.id` | `z2ui5` (personal tab), the class name (channel tab) |
| `teams_upn` | `user.userPrincipalName` | display only - see [Authentication](#authentication) |

plus every other URL parameter of the page except `app`, `endpoint`,
`themes`, `logon`, `sap-*` and `teams_*` (`--param` in the manifest). Read them from
`client->get( )-t_comp_params`, as the demo does
(`src/01/z2ui5_cl_tm_demo.clas.abap`):

```abap
DATA(params) = client->get( )-t_comp_params.
LOOP AT params REFERENCE INTO DATA(entry).
  IF to_lower( entry->n ) = `teams_theme`.
    theme = entry->v.
  ENDIF.
ENDLOOP.
```

`client->get_start_param( )` works too, but asks the page's URL first - where
a `teams_*` parameter would come from the URL, not from Teams.

The theme needs nothing from the app: UI5 follows Teams by itself.

The demo (`Z2UI5_CL_TM_DEMO`): a message strip "Running in Teams (desktop),
Teams theme dark" (or "Not running in Microsoft Teams"), a list of what Teams
reported, the SAP user next to the Teams user, and a *Roundtrip* button. It
is lint-clean for ABAP Standard, ABAP Cloud and the 7.02 downport.

## Limitations

- **Logon** - see [Authentication](#authentication): the logon happens in a
  window of Teams and its session has to reach the iframe as a third-party
  cookie; no single sign-on with the Teams user yet. This decides whether
  the PoC works in your landscape at all.
- **A session that ends while the app runs** is reported by the abap2UI5
  frontend ("Session expired"); the tab does not open the logon window by
  itself then - reload the tab.
- **Reachability**: the SAP host has to be reachable from every device that
  opens the tab.
- **Any class name**: the configuration page takes whatever class the user
  types, as `/sap/bc/z2ui5?app_start=<class>` does in a browser. Which apps a
  user may run is the apps' own authorization check, as everywhere in
  abap2UI5.
- **One personal tab per package**: the personal app shows the `--app` app;
  write a package per app for more (each gets its own id). Channel and chat
  tabs pick their app when they are added.
- **Not tested in a real Teams by CI** - see below.
- Mobile: the page is built with `sapUiSizeCompact` like the other host pages;
  not looked at on a phone.
- The abap2UI5 frontend is built to own its page; embedded, it still shows
  its busy indicator and may set the document title (embed control README,
  "Known limitations").

## What is tested

| | How |
|---|---|
| The tab page initializes TeamsJS, maps the Teams theme (default, dark, contrast, `--themes`) and follows its changes | Playwright, Chromium, `test/e2e/` - against `test/e2e/teams-stub.js`, UI5 1.136 and the 1.71 floor |
| The embedded app renders with the Teams context and answers a roundtrip | the same, with the BSP pages exactly as abapGit delivers them, under the README's CSP |
| Outside Teams, TeamsJS blocked, Teams silent, a bad `app` | the same |
| The real TeamsJS 2.59.0 with the page's integrity hash, in a browser tab | the same, with the file of the npm package (identical to the CDN's) |
| The logon: no session -> *Sign in* -> the logon page in a window (behind a logon that redirects to an identity provider and back) -> the app starts; the logon page without a logon; a `logon` parameter from outside | the same - the test server asks for a logon, the stub opens a real window |
| `logon.js`: paths, the answers of the service, the order of window and Storage Access API | `npm test`, in a sandbox |
| The configuration page: validity, Save -> `setConfig( )` with the tab URL, a refused save, an existing tab | the stub records every call |
| The app package: schema 1.30, URLs, ids, icons, the zip, option checks | `npm test` (offline, Microsoft's schema copy); the published schema in CI (online) |
| The BSP: abapGit format, page directory, ICF file names, generated = committed, the TeamsJS pin | `npm test`, `npm run bsp:check` |
| The demo app | abaplint (Standard, Cloud, 7.02), the abap2UI5 linter |

**Not verified - needs a Microsoft 365 tenant with Teams:** that Teams
installs the package (admin center, sideloading, Developer Portal
validation); the page in a real Teams iframe on the web, the desktop and
mobile (the real TeamsJS against a real host, its theme events, the context
values); the configuration dialog in Teams; **the logon against a real
system** - what an ICF node answers a `HEAD` without a session, the node
`/sap/bc/bsp/sap/z2ui5_tm` serving `auth.html` and its scripts, Teams'
authentication window on each client, the session cookies reaching the
iframe, the Storage Access API in Safari and the Mac and iOS webviews; the
`frame-ancestors` list; the ICM rewrite example; the approuter example.

## Next

The open points, in the order they should be taken:

1. **Run it in a real tenant.** Nothing below is worth building before the
   list under [What is tested](#what-is-tested), "Not verified", is worked
   through with a Microsoft 365 tenant and an SAP system reachable over
   https: the package installs, the tab loads in Teams on the web, the
   desktop and a phone, the logon window opens and its session reaches the
   iframe. It settles the `frame-ancestors` list, the Content-Security-Policy
   and the ICM rule of this README, what an ICF node answers the session
   check, and whether the BSP's second node serves the logon page.
2. **The logon window again when the session ends while the app runs.**
   Today the abap2UI5 frontend reports "Session expired" and the user
   reloads the tab. The tab page needs to hear of it - a hook in the
   abap2UI5 frontend or in the embed control.
3. **Single sign-on with the Teams user**: `getAuthToken( )` in the page and
   a token the SAP system accepts ([Authentication](#authentication)). It
   depends on the landscape (token exchange, or a proxy in front), so it
   will be a documented reference setup rather than code that fits every
   system - and the abap2UI5 frontend cannot send a token with its requests
   yet.
4. **One source for what embed-teams and embed-excel share.** `logon.js` and
   its test are the same bytes in both, kept in step by hand; the BSP
   build and the test server are copies as well. A shared package would end
   that.
5. **Stage 2: notifications from ABAP** - an ABAP API that sends a Teams
   activity feed notification through Microsoft Graph
   (`sendActivityNotification`): `activities` in the manifest, an Entra app
   with the application permission `TeamsActivity.Send`, the Graph call from
   ABAP, and a notification that opens the tab on the right app (deep link,
   `subPageId`).
6. **A first release**: a tag, a version in `changelog.txt`, and the
   "proof of concept" status gone - after point 1.

## Development

```bash
npm ci
npm run check        # ESLint, Prettier, Node tests, bsp:check, abaplint (Standard, Cloud), abap2UI5 linter, namespace rename
npm run e2e:build    # the demo app transpiled onto @abap2ui5/node-runtime
npm run e2e          # Playwright smoke test, UI5 1.136 and 1.71
npm run e2e:serve    # the test server, to look at: http://127.0.0.1:4310/
```

- `webapp/` holds the pages; `src/02` is **generated** from it and from the
  embed control in `node_modules` - edit `webapp/`, run `npm run bsp`, commit
  both. `npm run bsp:check` fails on a stale `src/02`.
- `npm run check:702` checks the 7.02 downport on a scratch copy in
  `build/702` (`src/` stays as it is); `npm run downport` alone rewrites
  `src/` in place.
- A new TeamsJS: change the version and the `integrity` hash in
  `webapp/index.html` and `webapp/config.html` and the pin in
  `package.json` together - `npm test` fails until all three agree.

AGENTS.md has the rules for changes; `changelog.txt` the history.

## Privacy

This app stores nothing and sends nothing anywhere but to the SAP system it
was written for: the pages are served by that system, the abap2UI5 app runs
there, and the Teams context values go to it as startup parameters. TeamsJS
comes from Microsoft's CDN and talks to the Teams client it runs in. What the
SAP system does with the data is its operator's privacy policy - write the
package with `--privacy-url` pointing at it.

## Terms of use

The software is provided under the MIT license (see [LICENSE](LICENSE)),
without warranty of any kind. For an app you roll out to users, write the
package with `--terms-url` pointing at your organisation's terms.

## Contributing

Issues and pull requests are welcome - see [CONTRIBUTING.md](CONTRIBUTING.md) for
what CI checks.

## License

MIT - see [LICENSE](LICENSE).
