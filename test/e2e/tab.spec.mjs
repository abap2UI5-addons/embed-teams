// The smoke test of the Teams app's pages: the BSP of src/02 as delivered,
// TeamsJS replaced by test/e2e/teams-stub.js (or the real TeamsJS of
// node_modules, for a page outside Teams), the demo app of src/01 on
// abap2UI5 in Node. It proves that the tab page initializes TeamsJS, maps
// the Teams theme to a UI5 theme and follows its changes, and starts the
// embedded abap2UI5 app with the Teams context; and that the configuration
// page saves a channel tab - not that a real Teams accepts the app: that
// takes a Microsoft 365 tenant (README, "What is tested").
import { test, expect } from "@playwright/test";
import fs from "node:fs";
import path from "node:path";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const require = createRequire(import.meta.url);
const STUB = fs.readFileSync(path.join(here, "teams-stub.js"), "utf8");
const REAL = fs.readFileSync(
  require.resolve("@microsoft/teams-js/dist/umd/MicrosoftTeams.min.js"),
  "utf8",
);
const BSP = "/sap/bc/ui5_ui5/sap/z2ui5_tm";
const TAB = `${BSP}/index.html`;
const CONFIG = `${BSP}/config.html`;
// the BSP's second ICF node - in the logon tests the one behind the logon
const BSP_LOGON = "/sap/bc/bsp/sap/z2ui5_tm";
const TEAMS_JS =
  /^https:\/\/res\.cdn\.office\.net\/teams-js\/[\d.]+\/js\/MicrosoftTeams\.min\.js$/;
const VALID_DOMAINS =
  "https://res.cdn.office.net/teams-js/validDomains/json/validDomains.json";
// the CDN answers with CORS headers, which crossorigin="anonymous" needs
const CORS = { "Access-Control-Allow-Origin": "*" };

// teams: what window.__stubTeams says (teams-stub.js), or "real" for the
// TeamsJS of node_modules, or "blocked" for a CDN that does not answer.
// everywhere: the stub for every page of the browser context - the window
// of a logon needs it as well.
async function open(
  page,
  { teams = {}, url = `${TAB}?app=Z2UI5_CL_TM_DEMO`, everywhere = false } = {},
) {
  const problems = [];
  const scope = everywhere ? page.context() : page;
  page.on("pageerror", (e) => problems.push(`pageerror: ${e.message}`));
  page.on("console", (m) => {
    const text = m.text();
    if (
      m.type() === "error" &&
      /Content.Security.Policy|Refused to|integrity/i.test(text)
    ) {
      problems.push(`csp: ${text}`);
    }
  });
  if (teams === "real") {
    // the page as delivered: the browser checks the integrity hash against
    // the file of the npm package (the CDN serves the same bytes)
    await page.route(TEAMS_JS, (route) =>
      route.fulfill({
        contentType: "text/javascript",
        body: REAL,
        headers: CORS,
      }),
    );
    // TeamsJS fetches the list of hosts it takes messages from - the reason
    // for res.cdn.office.net in connect-src (README, CSP)
    await page.route(VALID_DOMAINS, (route) =>
      route.fulfill({
        contentType: "application/json",
        body: JSON.stringify({ validOrigins: ["teams.microsoft.com"] }),
        headers: CORS,
      }),
    );
  } else if (teams === "blocked") {
    await page.route(TEAMS_JS, (route) => route.abort());
  } else {
    await scope.addInitScript((given) => {
      window.__stubTeams = given;
    }, teams);
    await scope.route(TEAMS_JS, (route) =>
      route.fulfill({
        contentType: "text/javascript",
        body: STUB,
        headers: CORS,
      }),
    );
    // the stub is not the file the integrity hash names: without the
    // attribute the browser takes it. Only that attribute goes - the rest of
    // the page is the BSP as delivered (the "real" tests keep it).
    await scope.route(
      /\/z2ui5_tm\/(index|config|auth)\.html/,
      async (route) => {
        const response = await route.fetch();
        const html = await response.text();
        const stripped = html.replace(/\s+integrity="sha384-[^"]+"/, "");
        if (stripped === html) throw new Error("no integrity attribute");
        await route.fulfill({ response, body: stripped });
      },
    );
  }
  await page.goto(url);
  return problems;
}

// the theme UI5 runs with - Theming (1.118 on) or the core's configuration
// (1.71) - and the stylesheet it loaded
async function ui5Theme(page) {
  return page.evaluate(() => {
    const link = document.querySelector('link[id="sap-ui-theme-sap.m"]');
    const Theming = window.sap.ui.require("sap/ui/core/Theming");
    return {
      theme: Theming
        ? Theming.getTheme()
        : window.sap.ui.getCore().getConfiguration().getTheme(),
      css: link ? link.getAttribute("href") : "",
    };
  });
}

// UI5 1.71 has no Horizon: its core takes the Quartz theme of the same kind
// instead (sap_horizon_dark -> sap_fiori_3_dark), which is what a system
// below 1.102 shows unless themes names the Quartz ones
const shown = (theme, project) =>
  project === "ui5-1.71" ? theme.replace(/^sap_horizon/, "sap_fiori_3") : theme;

const strip = (page, text) =>
  page.locator(".sapMMsgStrip").filter({ hasText: text });

test("in Teams: initializes, takes the Teams theme and starts the app with the context", async ({
  page,
}, { project }) => {
  const problems = await open(page);
  await expect(strip(page, "Running in Teams (desktop)")).toBeVisible();
  await expect(page.getByText("adele@contoso.example")).toBeVisible();
  await expect(page.getByText("en-us")).toBeVisible();
  await expect(page.locator("#z2ui5tm-message")).toBeHidden();
  const teams = await page.evaluate(() => window.__teams);
  expect(teams.calls.slice(0, 2)).toEqual(["app.initialize", "app.getContext"]);
  expect(teams.calls).toContain("app.registerOnThemeChangeHandler");
  const { theme, css } = await ui5Theme(page);
  expect(theme).toBe(shown("sap_horizon", project.name));
  expect(css).toContain(`/themes/${shown("sap_horizon", project.name)}/`);
  expect(problems).toEqual([]);
});

test("a dark Teams gets the dark UI5 theme, and the theme follows Teams", async ({
  page,
}, { project }) => {
  const want = (theme) => shown(theme, project.name);
  const problems = await open(page, { teams: { theme: "dark" } });
  await expect(strip(page, "Teams theme dark")).toBeVisible();
  expect((await ui5Theme(page)).theme).toBe(want("sap_horizon_dark"));
  expect((await ui5Theme(page)).css).toContain(
    `/themes/${want("sap_horizon_dark")}/`,
  );

  await page.evaluate(() => window.__teams.setTheme("contrast"));
  await expect
    .poll(async () => (await ui5Theme(page)).theme)
    .toBe(want("sap_horizon_hcb"));
  await page.evaluate(() => window.__teams.setTheme("default"));
  await expect
    .poll(async () => (await ui5Theme(page)).theme)
    .toBe(want("sap_horizon"));
  expect(problems).toEqual([]);
});

test("themes names the three UI5 themes - for a system below UI5 1.102", async ({
  page,
}) => {
  const problems = await open(page, {
    teams: { theme: "contrast" },
    url: `${TAB}?app=Z2UI5_CL_TM_DEMO&themes=sap_fiori_3,sap_fiori_3_dark,sap_fiori_3_hcb`,
  });
  await expect(strip(page, "Teams theme contrast")).toBeVisible();
  expect((await ui5Theme(page)).theme).toBe("sap_fiori_3_hcb");
  expect(problems).toEqual([]);
});

test("the embedded app is live: a roundtrip to the backend", async ({
  page,
}) => {
  const problems = await open(page);
  await expect(strip(page, "Running in Teams")).toBeVisible();
  await page.getByRole("button", { name: "Roundtrip" }).click();
  await expect(
    strip(page, "Roundtrip 1 answered by the SAP system"),
  ).toBeVisible();
  expect(problems).toEqual([]);
});

test("outside Teams the app runs and says so", async ({ page }, {
  project,
}) => {
  const problems = await open(page, { teams: { mode: "outside" } });
  await expect(page.locator("#z2ui5tm-message")).toContainText(
    "Not running in Microsoft Teams",
  );
  await expect(
    strip(page, "Not running in Microsoft Teams - open the app as a tab"),
  ).toBeVisible();
  expect((await ui5Theme(page)).theme).toBe(shown("sap_horizon", project.name));
  expect(problems).toEqual([]);
});

test("the real TeamsJS, integrity hash and all, in a browser tab", async ({
  page,
}) => {
  const problems = await open(page, { teams: "real" });
  await expect(page.locator("#z2ui5tm-message")).toContainText(
    "Not running in Microsoft Teams",
  );
  await expect(
    strip(page, "Not running in Microsoft Teams - open the app as a tab"),
  ).toBeVisible();
  expect(await page.evaluate(() => typeof window.microsoftTeams.app)).toBe(
    "object",
  );
  expect(problems).toEqual([]);
});

test("TeamsJS blocked: the app runs with a warning", async ({ page }) => {
  await open(page, { teams: "blocked" });
  await expect(page.locator("#z2ui5tm-message")).toContainText(
    "TeamsJS could not be loaded",
  );
  await expect(strip(page, "Not running in Microsoft Teams")).toBeVisible();
});

test("Teams does not answer: the app starts after the timeout", async ({
  page,
}) => {
  const problems = await open(page, { teams: { mode: "silent" } });
  await expect(page.locator("#z2ui5tm-message")).toContainText(
    "Teams did not answer",
    { timeout: 30_000 },
  );
  await expect(strip(page, "Not running in Microsoft Teams")).toBeVisible();
  expect(problems).toEqual([]);
});

test("a bad app parameter starts nothing and says why", async ({ page }) => {
  await open(page, { url: `${TAB}?app=%3Cscript%3E` });
  await expect(page.locator("#z2ui5tm-message")).toContainText(
    "is no ABAP class name",
  );
  await expect(page.locator(".sapMPage")).toHaveCount(0);
});

test("the configuration page saves a channel tab on this BSP", async ({
  page,
}) => {
  const problems = await open(page, {
    url: `${CONFIG}?app=Z2UI5_CL_TM_DEMO&sap-client=100&themes=a,b,c`,
  });
  const app = page.locator("#z2ui5tm-config-app");
  await expect(app).toHaveValue("Z2UI5_CL_TM_DEMO");
  await expect(page.locator("#z2ui5tm-config-status")).toContainText(
    "Save adds the tab with Z2UI5_CL_TM_DEMO",
  );
  expect(await page.evaluate(() => window.__teams.validity.at(-1))).toBe(true);

  await app.fill("not a class");
  await expect(page.locator("#z2ui5tm-config-status")).toContainText(
    "is no ABAP class name",
  );
  expect(await page.evaluate(() => window.__teams.validity.at(-1))).toBe(false);

  await app.fill("z2ui5_cl_tm_demo");
  await page.locator("#z2ui5tm-config-name").fill("SAP demo");
  expect(await page.evaluate(() => window.__teams.validity.at(-1))).toBe(true);
  expect(await page.evaluate(() => window.__teams.save())).toBe("success");
  const saved = await page.evaluate(() => window.__teams.savedConfig);
  const origin = new URL(page.url()).origin;
  const content = `${origin}${TAB}?app=Z2UI5_CL_TM_DEMO&sap-client=100&themes=a%2Cb%2Cc`;
  expect(saved).toEqual({
    entityId: "Z2UI5_CL_TM_DEMO",
    contentUrl: content,
    websiteUrl: content,
    suggestedDisplayName: "SAP demo",
  });
  expect(problems).toEqual([]);

  // the saved tab runs
  const tab = await page.context().newPage();
  const tabProblems = await open(tab, { url: saved.contentUrl });
  await expect(strip(tab, "Running in Teams")).toBeVisible();
  expect(tabProblems).toEqual([]);
});

test("the configuration page: an existing tab, a refused save, outside Teams", async ({
  page,
}) => {
  // configuring an existing tab: Teams hands back its entityId
  await open(page, {
    teams: { pageId: "Z2UI5_CL_OTHER", theme: "dark", failSave: "quota" },
    url: `${CONFIG}?app=Z2UI5_CL_TM_DEMO`,
  });
  await expect(page.locator("#z2ui5tm-config-app")).toHaveValue(
    "Z2UI5_CL_OTHER",
  );
  expect(
    await page.evaluate(() =>
      document.documentElement.getAttribute("data-teams-theme"),
    ),
  ).toBe("dark");
  expect(await page.evaluate(() => window.__teams.save())).toBe(
    "failure: quota",
  );
  await expect(page.locator("#z2ui5tm-config-status")).toContainText(
    "Teams did not save the tab: quota",
  );

  const outside = await page.context().newPage();
  await open(outside, {
    teams: { mode: "outside" },
    url: `${CONFIG}?app=Z2UI5_CL_TM_DEMO`,
  });
  await expect(outside.locator("#z2ui5tm-config-status")).toContainText(
    "Not running in Microsoft Teams",
  );
  await expect(outside.locator("#z2ui5tm-config-preview")).toHaveAttribute(
    "href",
    /\/z2ui5_tm\/index\.html\?app=Z2UI5_CL_TM_DEMO$/,
  );
});

// --- the logon ---------------------------------------------------------------
// The cookie z2ui5-logon=1 makes the test server a system that asks for a
// logon (server.mjs): the abap2UI5 service and the BSP's second node answer
// only with a session, the tab page itself is served without one.
async function askForLogon(page, baseURL) {
  await page
    .context()
    .addCookies([{ name: "z2ui5-logon", value: "1", url: baseURL }]);
}

test("no session: Sign in opens the logon page in a window of Teams, then the app starts", async ({
  page,
  baseURL,
}) => {
  await askForLogon(page, baseURL);
  const logon = `${BSP_LOGON}/auth.html`;
  const problems = await open(page, {
    everywhere: true,
    url: `${TAB}?app=Z2UI5_CL_TM_DEMO&sap-client=100&logon=${encodeURIComponent(logon)}`,
  });
  const message = page.locator("#z2ui5tm-message");
  await expect(message).toContainText("You are not signed in");
  await expect(page.locator("#z2ui5tm-message-close")).toBeHidden();
  // nothing of the app before the logon
  await expect(page.locator(".sapMPage")).toHaveCount(0);

  await page.getByRole("button", { name: "Sign in" }).click();
  await expect(strip(page, "Running in Teams (desktop)")).toBeVisible();
  await expect(message).toBeHidden();
  const teams = await page.evaluate(() => ({
    calls: window.__teams.calls,
    authUrl: window.__teams.authUrl,
  }));
  expect(teams.calls).toContain("authentication.authenticate");
  expect(teams.authUrl).toBe(
    `${baseURL}${logon}?sap-client=100&endpoint=%2Fsap%2Fbc%2Fz2ui5`,
  );
  // the logon is not handed to the app as a startup parameter
  await expect(page.getByText(logon)).toHaveCount(0);

  await page.getByRole("button", { name: "Roundtrip" }).click();
  await expect(
    strip(page, "Roundtrip 1 answered by the SAP system"),
  ).toBeVisible();
  expect(problems).toEqual([]);
});

test("no session, the logon page without a logon: it offers the SAP page, the app starts when the window is gone", async ({
  page,
  baseURL,
}) => {
  await askForLogon(page, baseURL);
  const problems = await open(page, {
    everywhere: true,
    teams: { mode: "outside" },
  });
  await expect(page.locator("#z2ui5tm-message")).toContainText(
    "You are not signed in",
  );
  const [popup] = await Promise.all([
    page.waitForEvent("popup"),
    page.getByRole("button", { name: "Sign in" }).click(),
  ]);
  // auth.html next to the tab page - the default, not behind the logon
  expect(new URL(popup.url()).pathname).toBe(`${BSP}/auth.html`);
  await expect(popup.locator("#z2ui5tm-auth-status")).toContainText(
    "not behind the logon of the SAP system",
  );
  await popup.getByRole("link", { name: "Open the SAP logon" }).click();
  await popup.waitForURL(/\/sap\/bc\/z2ui5/);
  await popup.close();

  await expect(
    strip(page, "Not running in Microsoft Teams - open the app as a tab"),
  ).toBeVisible();
  await expect(page.locator("#z2ui5tm-message")).toContainText(
    "Not running in Microsoft Teams",
  );
  expect(problems).toEqual([]);
});

test("a logon parameter from outside is not opened", async ({
  page,
  baseURL,
}) => {
  await askForLogon(page, baseURL);
  await open(page, {
    everywhere: true,
    url: `${TAB}?app=Z2UI5_CL_TM_DEMO&logon=${encodeURIComponent("https://evil.example/auth.html")}`,
  });
  await page.getByRole("button", { name: "Sign in" }).click();
  await expect
    .poll(() => page.evaluate(() => window.__teams.authUrl))
    .toBe(`${baseURL}${BSP}/auth.html?endpoint=%2Fsap%2Fbc%2Fz2ui5`);
});
