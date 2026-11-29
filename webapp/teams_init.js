// Runs right after TeamsJS (or after its script failed to load), on the tab
// page (index.html) and on the configuration page (config.html).
//
// 1. Starts microsoftTeams.app.initialize( ) at once and then asks for the
//    context - the page has to call initialize( ) before Teams shows it, and
//    every other TeamsJS call waits for it.
// 2. Publishes window.z2ui5tm for host.js and config.js:
//      ready         a promise of { status, context, error }:
//                      "teams"    initialized, context is app.getContext( )
//                      "outside"  TeamsJS refused - no Teams around the page
//                                 (a browser tab: "No Parent window found")
//                      "timeout"  no answer within TEAMS_TIMEOUT_MS - a frame
//                                 that is not Teams, or a host that hangs
//                      "missing"  TeamsJS is not on the page (CDN or CSP)
//      ui5Theme      Teams theme -> UI5 theme: default -> sap_horizon,
//                    dark -> sap_horizon_dark, contrast -> sap_horizon_hcb;
//                    any other ("glass", or none) -> the default one. The
//                    URL parameter themes=<default>,<dark>,<contrast> names
//                    three others (sap_fiori_3,... below UI5 1.102).
//      onThemeChange registers a handler for Teams' theme changes (once
//                    initialized; nothing outside Teams).
//
// A plain script, not a UI5 module: config.html has no UI5. UI5 1.71 and the
// Teams webviews are the floor - nothing newer than ES2017 here.
(function () {
  "use strict";
  var TEAMS_TIMEOUT_MS = 8000;
  var DEFAULT_THEMES = ["sap_horizon", "sap_horizon_dark", "sap_horizon_hcb"];
  var THEME = /^[a-z][a-z0-9_]{0,39}$/;

  function themes() {
    var given = new URLSearchParams(window.location.search).get("themes");
    if (!given) return DEFAULT_THEMES;
    var list = given.split(",").map(function (t) {
      return t.trim();
    });
    var valid =
      list.length === 3 &&
      list.every(function (t) {
        return THEME.test(t);
      });
    return valid ? list : DEFAULT_THEMES;
  }

  function ui5Theme(teamsTheme) {
    var list = themes();
    if (teamsTheme === "dark") return list[1];
    if (teamsTheme === "contrast") return list[2];
    return list[0];
  }

  var teams = window.microsoftTeams;
  var ready;
  if (!teams || !teams.app || typeof teams.app.initialize !== "function") {
    ready = Promise.resolve({ status: "missing", context: null });
  } else {
    var answer = new Promise(function (resolve) {
      try {
        teams.app
          .initialize()
          .then(function () {
            return teams.app.getContext();
          })
          .then(
            function (context) {
              resolve({ status: "teams", context: context || {} });
            },
            function (error) {
              resolve({ status: "outside", context: null, error: error });
            },
          );
      } catch (error) {
        resolve({ status: "outside", context: null, error: error });
      }
    });
    var timeout = new Promise(function (resolve) {
      setTimeout(function () {
        resolve({ status: "timeout", context: null });
      }, TEAMS_TIMEOUT_MS);
    });
    ready = Promise.race([answer, timeout]);
  }

  window.z2ui5tm = {
    ready: ready,
    ui5Theme: ui5Theme,
    onThemeChange: function (handler) {
      ready.then(function (info) {
        if (info.status !== "teams") return;
        teams.app.registerOnThemeChangeHandler(function (theme) {
          handler(theme);
        });
      });
    },
  };
})();
