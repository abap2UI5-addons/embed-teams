// The BSP of src/02 and the pages in it: what abapGit needs to pull it
// without a diff, and the rules of the pages that break silently - in
// Teams, where no test of ours runs (AGENTS.md, "Rules for the pages").
import { test } from "node:test";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync, readdirSync } from "node:fs";
import { dirname, join } from "node:path";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";
import vm from "node:vm";
import {
  buildFiles,
  sicfFileName,
  ICF_URLS,
  BSP,
} from "../scripts/build-bsp.mjs";

const require = createRequire(import.meta.url);
const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const webapp = (name) => readFileSync(join(root, "webapp", name), "utf8");
const PAGES = ["index.html", "config.html", "auth.html"];

test("src/02 is what scripts/build-bsp.mjs builds", () => {
  const files = buildFiles();
  const dir = join(root, "src", "02");
  assert.deepEqual(readdirSync(dir).sort(), [...files.keys()].sort());
  for (const [name, content] of files) {
    assert.equal(
      readFileSync(join(dir, name), "utf8"),
      content,
      `src/02/${name} is stale - npm run bsp`,
    );
  }
});

test("pages in abapGit's format: 255-character rows, LF, no final newline", () => {
  for (const [name, content] of buildFiles()) {
    if (!name.startsWith(`${BSP}.wapa.`) || name.endsWith(".wapa.xml"))
      continue;
    assert.ok(!content.includes("\r"), name);
    assert.ok(!content.endsWith("\n"), name);
    for (const line of content.split("\n"))
      assert.equal(line.length, 255, name);
  }
});

test("every page is in the page directory, the start page is index.html", () => {
  const files = buildFiles();
  const wapa = files.get(`${BSP}.wapa.xml`);
  assert.ok(wapa.startsWith("\uFEFF<?xml"));
  const pages = [...wapa.matchAll(/<PAGENAME>([^<]+)<\/PAGENAME>/g)].map(
    (m) => m[1],
  );
  for (const page of pages) {
    // CL_O2_API_PAGES=>CREATE_NEW_PAGE: anything else is invalid_name, and
    // abapGit fails the whole BSP
    assert.match(page, /^[A-Za-z0-9_./]+$/, `${page}: no BSP page name`);
    const file = `${BSP}.wapa.${page.replace(/\//g, "_-").toLowerCase()}`;
    assert.ok(files.has(file), `${page} -> ${file}`);
  }
  const pageFiles = [...files.keys()].filter(
    (f) => f.startsWith(`${BSP}.wapa.`) && f !== `${BSP}.wapa.xml`,
  );
  assert.equal(pageFiles.length, pages.length);
  assert.match(
    wapa,
    /<PAGENAME>index\.html<\/PAGENAME>\n\s+<MIMETYPE>text\/html<\/MIMETYPE>\n\s+<IS_START_PAGE>X<\/IS_START_PAGE>/,
  );
  for (const page of [
    "config.html",
    "config.js",
    "auth.html",
    "auth.js",
    "logon.js",
    "teams_init.js",
    "host.js",
    "thirdparty/z2ui5/embed/Container.js",
  ]) {
    assert.ok(pages.includes(page), page);
  }
});

test("the ICF nodes carry abapGit's file names", () => {
  assert.deepEqual(ICF_URLS, [
    "/sap/bc/ui5_ui5/sap/z2ui5_tm/",
    "/sap/bc/bsp/sap/z2ui5_tm/",
  ]);
  for (const url of ICF_URLS) {
    const hash = createHash("sha1").update(url).digest("hex").slice(0, 25);
    assert.equal(sicfFileName(url), `z2ui5_tm       ${hash}.sicf.xml`);
  }
});

test("TeamsJS: Microsoft's CDN, the version of package-lock.json, its integrity hash", () => {
  const version = require("@microsoft/teams-js/package.json").version;
  const lock = JSON.parse(
    readFileSync(join(root, "package-lock.json"), "utf8"),
  );
  assert.equal(
    lock.packages["node_modules/@microsoft/teams-js"].version,
    version,
  );
  const file =
    require.resolve("@microsoft/teams-js/dist/umd/MicrosoftTeams.min.js");
  const hash = `sha384-${createHash("sha384").update(readFileSync(file)).digest("base64")}`;
  for (const name of PAGES) {
    const html = webapp(name);
    const tags = [...html.matchAll(/<script\b([^>]*)>/g)].map((m) => m[1]);
    const teams = tags.filter((t) => /MicrosoftTeams/.test(t));
    assert.equal(teams.length, 1, `${name}: one TeamsJS`);
    assert.match(
      teams[0],
      new RegExp(
        `src="https://res\\.cdn\\.office\\.net/teams-js/${version.replace(/\./g, "\\.")}/js/MicrosoftTeams\\.min\\.js"`,
      ),
      `${name}: TeamsJS ${version} from res.cdn.office.net`,
    );
    assert.ok(
      teams[0].includes(`integrity="${hash}"`),
      `${name}: integrity ${hash}`,
    );
    assert.match(teams[0], /crossorigin="anonymous"/, name);
  }
});

test("the pages load TeamsJS first, then teams_init.js, then the rest", () => {
  for (const name of PAGES) {
    const html = webapp(name);
    const head = html.slice(0, html.indexOf("</head>"));
    const teams = head.indexOf("res.cdn.office.net/teams-js/");
    const init = head.indexOf('src="teams_init.js"');
    assert.ok(teams >= 0 && init > teams, `${name}: TeamsJS, teams_init`);
    const next = head.indexOf(
      {
        "index.html": 'src="resources/sap-ui-core.js"',
        "config.html": 'src="config.js"',
        "auth.html": 'src="auth.js"',
      }[name],
    );
    assert.ok(next > init, `${name}: after teams_init.js`);
    if (name === "config.html") continue;
    // the logon before whatever starts the app or reports the session
    const logon = head.indexOf('src="logon.js"');
    assert.ok(logon > init && next > logon, `${name}: logon.js in between`);
  }
});

test("the pages have no inline script and no inline handler", () => {
  for (const name of PAGES) {
    const html = webapp(name);
    for (const m of html.matchAll(/<script\b([^>]*)>([\s\S]*?)<\/script>/g)) {
      assert.match(m[1], /\bsrc=/, `${name}: a script without src`);
      assert.equal(m[2].trim(), "", `${name}: inline script`);
    }
    assert.doesNotMatch(
      html,
      /\son[a-z]+\s*=/i,
      `${name}: inline event handler`,
    );
  }
});

test("UI5 is bootstrapped from the system, frameable, with the page's roots", () => {
  const html = webapp("index.html");
  assert.match(html, /data-sap-ui-frameOptions="allow"/);
  assert.doesNotMatch(html, /frameOptions="(trusted|deny)"/);
  assert.match(html, /data-sap-ui-theme="sap_horizon"/);
  assert.match(html, /"z2ui5\.embed": "\.\/thirdparty\/z2ui5\/embed\/"/);
  assert.match(html, /data-sap-ui-oninit="module:z2ui5tm\/host"/);
  assert.doesNotMatch(webapp("config.html"), /sap-ui-core/);
  assert.doesNotMatch(webapp("auth.html"), /sap-ui-core/);
});

test("the scripts stay on the UI5 1.71 floor and away from eval and markup", () => {
  const js = ["host.js", "teams_init.js", "config.js", "auth.js", "logon.js"]
    .map(webapp)
    .join("\n");
  assert.doesNotMatch(
    js,
    /\beval\s*\(|new Function|innerHTML|outerHTML|insertAdjacentHTML|document\.write/,
  );
  assert.doesNotMatch(js, /sap\/ui\/core\/(Lib|Element)"|sap\.ui\.core\.Lib\b/);
  assert.match(
    webapp("host.js"),
    /sap\.ui\.define\(\["z2ui5\/embed\/Container"\]/,
  );
  // sap/ui/core/Theming (1.118) only when the core has it loaded already
  assert.match(
    webapp("host.js"),
    /sap\.ui\.require\("sap\/ui\/core\/Theming"\)/,
  );
  assert.doesNotMatch(webapp("host.js"), /sap\.ui\.define\([^)]*Theming/);
});

// teams_init.js in a sandbox: window, the URL and TeamsJS as given
function teamsInit(search, microsoftTeams) {
  const window = { location: { search }, microsoftTeams };
  vm.runInNewContext(webapp("teams_init.js"), {
    window,
    URLSearchParams,
    Promise,
    // the timeout of an answer must not keep the test run alive
    setTimeout: (fn, ms) => setTimeout(fn, ms).unref(),
  });
  return window.z2ui5tm;
}

test("the Teams theme maps to a UI5 theme", () => {
  const map = teamsInit("").ui5Theme;
  assert.equal(map("default"), "sap_horizon");
  assert.equal(map("dark"), "sap_horizon_dark");
  assert.equal(map("contrast"), "sap_horizon_hcb");
  // a theme Teams adds later ("glass"), or none: the default one
  assert.equal(map("glass"), "sap_horizon");
  assert.equal(map(undefined), "sap_horizon");

  const fiori = teamsInit(
    "?themes=sap_fiori_3,sap_fiori_3_dark,sap_fiori_3_hcb",
  ).ui5Theme;
  assert.equal(fiori("default"), "sap_fiori_3");
  assert.equal(fiori("dark"), "sap_fiori_3_dark");
  assert.equal(fiori("contrast"), "sap_fiori_3_hcb");

  // anything else in themes is ignored, never put into a URL of UI5
  for (const bad of ["a,b", "a,b,c,d", "a,b,../x", "a,b,C"]) {
    assert.equal(
      teamsInit(`?themes=${encodeURIComponent(bad)}`).ui5Theme("dark"),
      "sap_horizon_dark",
      bad,
    );
  }
});

test("teams_init.js reports what TeamsJS answered", async () => {
  assert.equal((await teamsInit("", undefined).ready).status, "missing");

  const context = { app: { theme: "dark" } };
  const inTeams = {
    app: {
      initialize: () => Promise.resolve(),
      getContext: () => Promise.resolve(context),
    },
  };
  const info = await teamsInit("", inTeams).ready;
  assert.equal(info.status, "teams");
  assert.equal(info.context, context);

  const outside = {
    app: {
      initialize: () =>
        Promise.reject(
          new Error("Initialization Failed. No Parent window found."),
        ),
    },
  };
  assert.equal((await teamsInit("", outside).ready).status, "outside");
});

test("an ABAP class name has 30 characters, the namespace included", () => {
  for (const name of ["host.js", "config.js"]) {
    const source = webapp(name).match(/CLASS_NAME = (\/.+\/);/)[1];
    const pattern = new RegExp(source.slice(1, -1));
    assert.ok(pattern.test("Z2UI5_CL_TM_DEMO"), name);
    assert.ok(pattern.test("/ABCDEFGHIJ/CL_TM_DEMO"), name);
    assert.ok(pattern.test("A".repeat(30)), name);
    assert.ok(!pattern.test("A".repeat(31)), name);
    assert.ok(!pattern.test(`/ABCDEFGHIJ/${"A".repeat(19)}`), name);
  }
});
