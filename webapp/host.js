// The host page of the abap2UI5 Teams app - the document of the tab.
//
// Teams shows a tab as an iframe of this page, and the page has to load
// TeamsJS and call microsoftTeams.app.initialize( ) itself. The system's own
// abap2UI5 page loads no foreign script (and locks itself with frameOptions
// trusted). So the Teams app brings this page: TeamsJS in its head
// (teams_init.js starts it), the system's UI5, and the abap2UI5 app embedded
// with z2ui5.embed.Container (@abap2ui5/embed-control), which loads the
// frontend from <endpoint>?z2ui5-bundle of this same server.
//
// URL parameters (the manifest's contentUrl, or the one the configuration
// page saved for a channel or chat tab, carries them):
//   app        the ABAP class to start (default Z2UI5_CL_TM_DEMO)
//   endpoint   the abap2UI5 service on this server (default /sap/bc/z2ui5);
//              the control refuses anything that is not a path here
//   themes     <default>,<dark>,<contrast> - the UI5 themes for Teams' three
//              themes (teams_init.js; default sap_horizon, sap_horizon_dark,
//              sap_horizon_hcb)
//   logon      the logon page on this server, when it is not auth.html next
//              to this page - the copy of auth.html that is behind the SAP
//              logon (see below)
//   any other  handed to the app as a startup parameter
//              (client->get_start_param( ) / get( )-t_comp_params), except
//              the sap-* parameters of the system and the teams_* ones below
// The app also gets what app.getContext( ) reported - empty outside Teams:
//   teams_host    app.host.name         Teams, Outlook, Office, ...
//   teams_client  app.host.clientType   desktop, web, android, ios, ...
//   teams_theme   app.theme             default, dark, contrast
//   teams_locale  app.locale            en-us, de-de, ...
//   teams_frame   page.frameContext     content, ...
//   teams_page    page.id               the tab's entityId
//   teams_upn     user.userPrincipalName - a hint for display, never proof
//                 of who the user is (TeamsJS says the same): the SAP logon
//                 decides who runs the app
//
// The logon: before the app starts, the page asks the service whether there
// is a session (logon.js). Where there is none - the page itself is served
// without a logon, or the frame does not get the session's cookies - it
// shows "Sign in" and opens the logon page in a top-level window of Teams
// (authentication.authenticate), where a SAML logon works; the app starts
// when the session is there.
//
// The UI5 theme follows the Teams theme: set before the app starts and
// again whenever Teams reports a change. Outside Teams (a plain browser
// tab, for testing) the same page runs the same app with a message that
// Teams is not there. UI5 1.71 is the floor: nothing here is newer.
sap.ui.define(["z2ui5/embed/Container"], (Container) => {
  "use strict";

  const DEFAULT_APP = "Z2UI5_CL_TM_DEMO";
  const DEFAULT_ENDPOINT = "/sap/bc/z2ui5";
  // an ABAP class name, with a namespace like /ABC/ - 30 characters at most,
  // the namespace included
  const CLASS_NAME = /^(?=.{1,30}$)(\/[A-Z0-9_]{1,10}\/)?[A-Z0-9_]{1,30}$/;
  // not handed to the app: the page's own, the system's and the context's
  const RESERVED = /^(app|endpoint|themes|logon|sap-.*|teams_.*)$/i;

  function byId(id) {
    return document.getElementById(id);
  }

  // One line above the app - plain DOM and textContent, so it shows even
  // when UI5 or the frontend could not start, and never as markup.
  function showMessage(text, kind) {
    const box = byId("z2ui5tm-message");
    if (!box) return;
    byId("z2ui5tm-message-text").textContent = text;
    byId("z2ui5tm-message-action").hidden = true;
    byId("z2ui5tm-message-close").hidden = false;
    box.className = `z2ui5tmMessage z2ui5tmMessage-${kind}`;
    box.hidden = false;
  }

  // The message with one button, for the logon: a promise settled by the
  // click. No close button - the app does not start before the answer.
  function ask(text, label) {
    return new Promise((resolve) => {
      showMessage(text, "warning");
      const action = byId("z2ui5tm-message-action");
      byId("z2ui5tm-message-close").hidden = true;
      action.textContent = label;
      action.hidden = false;
      action.addEventListener("click", () => resolve(), { once: true });
    });
  }

  function hideMessage() {
    byId("z2ui5tm-message").hidden = true;
  }

  function wireMessageClose() {
    const close = byId("z2ui5tm-message-close");
    if (!close) return;
    close.addEventListener("click", () => {
      byId("z2ui5tm-message").hidden = true;
    });
  }

  function readParams() {
    const query = new URLSearchParams(window.location.search);
    const params = {};
    query.forEach((value, name) => {
      if (RESERVED.test(name)) return;
      if (params[name] === undefined) params[name] = value;
      else params[name] = [].concat(params[name], value);
    });
    return {
      app: (query.get("app") || DEFAULT_APP).trim().toUpperCase(),
      endpoint: (query.get("endpoint") || DEFAULT_ENDPOINT).trim(),
      logon: query.get("logon"),
      params,
    };
  }

  // sap/ui/core/Theming (UI5 1.118 and later, loaded by the core there);
  // below that the core's applyTheme( ) - asked for without a request, so
  // UI5 1.71 does not look for a module it does not have
  function applyTheme(theme) {
    const Theming = sap.ui.require("sap/ui/core/Theming");
    if (Theming && typeof Theming.setTheme === "function") {
      if (Theming.getTheme() !== theme) Theming.setTheme(theme);
      return;
    }
    const core = sap.ui.getCore();
    if (core.getConfiguration().getTheme() !== theme) core.applyTheme(theme);
  }

  function contextParams(context) {
    const c = context || {};
    const app = c.app || {};
    const host = app.host || {};
    const page = c.page || {};
    const user = c.user || {};
    return {
      teams_host: host.name || "",
      teams_client: host.clientType || "",
      teams_theme: app.theme || "",
      teams_locale: app.locale || "",
      teams_frame: page.frameContext || "",
      teams_page: page.id || "",
      teams_upn: user.userPrincipalName || "",
    };
  }

  function report(info) {
    if (info.status === "missing") {
      showMessage(
        "TeamsJS could not be loaded - the app runs, but without " +
          "Teams. Is res.cdn.office.net reachable and allowed by the " +
          "Content-Security-Policy?",
        "warning",
      );
    } else if (info.status === "timeout") {
      showMessage(
        "Teams did not answer - the app runs, but without the Teams " +
          "context.",
        "warning",
      );
    } else if (info.status === "outside") {
      showMessage(
        "Not running in Microsoft Teams - the app runs, but without " +
          "the Teams context. Open it as a tab in Teams.",
        "info",
      );
    }
  }

  // The session of the abap2UI5 service, before the app starts (logon.js).
  // The window is Teams' own (authentication.authenticate) - it reaches the
  // logon page on the desktop and on a phone as well; outside Teams a
  // window of the browser.
  function signedIn(page, info) {
    const logon = window.z2ui5Logon;
    if (!logon) return Promise.resolve("unknown");
    const own = new URL("auth.html", window.location.href).pathname;
    const target = new URL(
      logon.withSap(logon.path(page.logon, own)),
      window.location.origin,
    );
    target.searchParams.set("endpoint", page.endpoint);
    const teams = window.microsoftTeams;
    const inTeams =
      info.status === "teams" &&
      teams.authentication &&
      typeof teams.authentication.authenticate === "function";
    return logon.ensure({
      endpoint: logon.withSap(logon.path(page.endpoint, DEFAULT_ENDPOINT)),
      logonUrl: target.href,
      open: (url) =>
        inTeams
          ? teams.authentication.authenticate({ url, width: 600, height: 640 })
          : logon.openWindow(url),
      ask,
      done: hideMessage,
    });
  }

  function start() {
    wireMessageClose();
    const page = readParams();
    if (!CLASS_NAME.test(page.app)) {
      showMessage(
        `'${page.app}' is no ABAP class name - check the URL ` +
          "parameter app of the tab.",
        "error",
      );
      return;
    }
    const teams = window.z2ui5tm;
    const ready = teams
      ? teams.ready
      : Promise.resolve({ status: "missing", context: null });
    let info;
    ready
      .then((answer) => {
        info = answer;
        return signedIn(page, info);
      })
      .then(() => startApp(page, teams, info));
  }

  function startApp(page, teams, info) {
    report(info);
    const context = info.status === "teams" ? info.context : null;
    if (teams) {
      applyTheme(teams.ui5Theme(context && context.app && context.app.theme));
      teams.onThemeChange((theme) => applyTheme(teams.ui5Theme(theme)));
    }
    const params = Object.assign({}, page.params, contextParams(context));
    const container = new Container("z2ui5tmContainer", {
      app: page.app,
      endpoint: page.endpoint,
      params,
      width: "100%",
      height: "100%",
    });
    container.attachComponentFailed((event) => {
      const reason = event.getParameter("reason");
      showMessage(
        `The app ${page.app} could not start: ` +
          `${(reason && reason.message) || reason}`,
        "error",
      );
    });
    container.placeAt("z2ui5tm-app");
  }

  start();
});
