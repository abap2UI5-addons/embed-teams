// A stand-in for TeamsJS in the smoke test: the tests answer
// https://res.cdn.office.net/teams-js/<version>/js/MicrosoftTeams.min.js with
// this file. It models only what the pages use - app.initialize( ),
// app.getContext( ), app.registerOnThemeChangeHandler( ),
// pages.config.setValidityState / registerOnSaveHandler / setConfig and
// authentication.authenticate / notifySuccess - and records every call in
// window.__teams, where the tests read it.
//
// authentication.authenticate({ url }) opens the URL in a real window, as
// Teams does, and settles when the page in it calls notifySuccess( ) (which
// closes it) or when the window is closed by hand ("CancelledByUser").
//
// window.__stubTeams (set by the test before the page loads):
//   mode         "teams" (default): initialize( ) resolves, getContext( )
//                answers with the context below; "outside": initialize( )
//                rejects like TeamsJS in a browser tab ("No Parent window
//                found"); "silent": initialize( ) never settles
//   theme        app.theme (default "default")
//   pageId       page.id (default "z2ui5" on the tab, "" on config.html)
//   upn          user.userPrincipalName
//   failSave     setConfig( ) rejects with this message
// The tests drive it with window.__teams.setTheme(theme) (Teams changes its
// theme) and window.__teams.save( ) (the user presses Save in the "Add a tab"
// dialog; resolves with "success" or "failure: <reason>").
(function () {
  "use strict";
  var given = window.__stubTeams || {};
  var mode = given.mode || "teams";
  var config = /config\.html$/.test(window.location.pathname);

  var state = {
    initialized: false,
    calls: [],
    themeHandlers: [],
    saveHandler: null,
    validity: [],
    savedConfig: null,
    setTheme: function (theme) {
      context.app.theme = theme;
      state.themeHandlers.forEach(function (h) {
        h(theme);
      });
    },
    save: function () {
      return new Promise(function (resolve) {
        if (!state.saveHandler) {
          resolve("no save handler");
          return;
        }
        state.saveHandler({
          result: {},
          notifySuccess: function () {
            resolve("success");
          },
          notifyFailure: function (reason) {
            resolve("failure: " + reason);
          },
        });
      });
    },
  };
  window.__teams = state;

  var context = {
    app: {
      theme: given.theme || "default",
      locale: "en-us",
      sessionId: "s-1",
      host: { name: "Teams", clientType: "desktop", sessionId: "h-1" },
    },
    page: {
      id: given.pageId !== undefined ? given.pageId : config ? "" : "z2ui5",
      frameContext: config ? "settings" : "content",
    },
    user: {
      id: "00000000-0000-0000-0000-000000000001",
      userPrincipalName: given.upn || "adele@contoso.example",
    },
    dialogParameters: {},
  };

  function needsInit(name) {
    state.calls.push(name);
    if (!state.initialized) {
      throw new Error(
        "The library has not yet been initialized (" + name + ")",
      );
    }
  }

  window.microsoftTeams = {
    app: {
      initialize: function () {
        state.calls.push("app.initialize");
        if (mode === "outside") {
          return Promise.reject(
            new Error("Initialization Failed. No Parent window found."),
          );
        }
        if (mode === "silent") return new Promise(function () {});
        state.initialized = true;
        return Promise.resolve();
      },
      getContext: function () {
        needsInit("app.getContext");
        return Promise.resolve(JSON.parse(JSON.stringify(context)));
      },
      registerOnThemeChangeHandler: function (handler) {
        needsInit("app.registerOnThemeChangeHandler");
        state.themeHandlers.push(handler);
      },
    },
    authentication: {
      authenticate: function (parameters) {
        needsInit("authentication.authenticate");
        state.authUrl = parameters.url;
        return new Promise(function (resolve, reject) {
          var opened = window.open(parameters.url, "_blank");
          state.authDone = function (result) {
            state.authDone = null;
            resolve(result);
          };
          var timer = setInterval(function () {
            if (!opened || !opened.closed) return;
            clearInterval(timer);
            if (state.authDone) reject(new Error("CancelledByUser"));
          }, 100);
        });
      },
      notifySuccess: function (result) {
        needsInit("authentication.notifySuccess");
        var parent = window.opener && window.opener.__teams;
        if (parent && parent.authDone) parent.authDone(result);
        window.close();
      },
    },
    pages: {
      config: {
        setValidityState: function (valid) {
          needsInit("pages.config.setValidityState");
          state.validity.push(valid);
        },
        registerOnSaveHandler: function (handler) {
          needsInit("pages.config.registerOnSaveHandler");
          state.saveHandler = handler;
        },
        setConfig: function (instanceConfig) {
          needsInit("pages.config.setConfig");
          if (given.failSave) return Promise.reject(new Error(given.failSave));
          state.savedConfig = instanceConfig;
          return Promise.resolve();
        },
      },
    },
  };
})();
