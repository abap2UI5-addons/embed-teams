// The configuration page of the channel and chat tab: the user names the
// abap2UI5 app (an ABAP class) and the tab, Teams' Save button stores the tab
// with microsoftTeams.pages.config.setConfig( ):
//
//   entityId              the class name - Teams hands it back as page.id
//                         when the tab is opened or configured again
//   contentUrl            index.html next to this page, with app=<class> and
//                         every other parameter of this page's own URL (the
//                         manifest's configurationUrl carries sap-client,
//                         endpoint, themes, ... - they reach the tab as they
//                         reach the personal tab)
//   websiteUrl            the same page, for "Open in browser"
//   suggestedDisplayName  the tab name
//
// Save is enabled (setValidityState) only for a valid class name and a tab
// name. The page stays on its own origin: contentUrl is always index.html of
// this BSP, never a URL from outside. Outside Teams the page says so and
// still shows the tab page the form would save, as a link - for testing.
(function () {
  "use strict";
  var DEFAULT_APP = "Z2UI5_CL_TM_DEMO";
  var DEFAULT_NAME = "abap2UI5";
  var CLASS_NAME = /^(?=.{1,30}$)(\/[A-Z0-9_]{1,10}\/)?[A-Z0-9_]{1,30}$/;
  // this page's own parameters, not handed on to the tab
  var OWN = /^(app|name)$/i;

  var teams = window.microsoftTeams;
  var z2ui5tm = window.z2ui5tm;
  var appInput = document.getElementById("z2ui5tm-config-app");
  var nameInput = document.getElementById("z2ui5tm-config-name");
  var status = document.getElementById("z2ui5tm-config-status");
  var preview = document.getElementById("z2ui5tm-config-preview");
  var inTeams = false;
  // what the status line says while the form is valid outside Teams
  var notice = { text: "", kind: "info" };

  function current() {
    var app = appInput.value.trim().toUpperCase();
    var name = nameInput.value.trim();
    return {
      app: app,
      name: name,
      valid: CLASS_NAME.test(app) && name.length > 0 && name.length <= 128,
    };
  }

  function contentUrl(app) {
    var url = new URL("index.html", window.location.href);
    var query = new URLSearchParams();
    query.set("app", app);
    new URLSearchParams(window.location.search).forEach(function (v, n) {
      if (!OWN.test(n)) query.append(n, v);
    });
    url.search = query.toString();
    return url.href;
  }

  function setStatus(text, kind) {
    status.textContent = text;
    status.className = "z2ui5tmConfigStatus z2ui5tmConfigStatus-" + kind;
  }

  function update() {
    var c = current();
    if (!CLASS_NAME.test(c.app)) {
      setStatus("'" + c.app + "' is no ABAP class name.", "error");
    } else if (!c.name) {
      setStatus("The tab needs a name.", "error");
    } else if (inTeams) {
      setStatus("Save adds the tab with " + c.app + ".", "info");
    } else {
      setStatus(notice.text, notice.kind);
    }
    var url = c.valid ? contentUrl(c.app) : "";
    preview.textContent = url;
    if (url) preview.href = url;
    else preview.removeAttribute("href");
    if (inTeams) teams.pages.config.setValidityState(c.valid);
  }

  function setTheme(theme) {
    document.documentElement.setAttribute(
      "data-teams-theme",
      theme === "dark" || theme === "contrast" ? theme : "default",
    );
  }

  function onSave(saveEvent) {
    var c = current();
    if (!c.valid) {
      saveEvent.notifyFailure("invalid app or tab name");
      return;
    }
    var url = contentUrl(c.app);
    teams.pages.config
      .setConfig({
        entityId: c.app,
        contentUrl: url,
        websiteUrl: url,
        suggestedDisplayName: c.name,
      })
      .then(
        function () {
          saveEvent.notifySuccess();
        },
        function (error) {
          var text = String((error && error.message) || error);
          setStatus("Teams did not save the tab: " + text, "error");
          saveEvent.notifyFailure(text);
        },
      );
  }

  var query = new URLSearchParams(window.location.search);
  appInput.value = (query.get("app") || DEFAULT_APP).trim().toUpperCase();
  nameInput.value = (query.get("name") || DEFAULT_NAME).trim();
  appInput.addEventListener("input", update);
  nameInput.addEventListener("input", update);
  setTheme("default");
  update();

  if (!z2ui5tm) {
    notice = { text: "TeamsJS could not be loaded.", kind: "warning" };
    update();
    return;
  }
  z2ui5tm.ready.then(function (info) {
    if (info.status !== "teams") {
      notice = {
        text:
          info.status === "missing"
            ? "TeamsJS could not be loaded."
            : "Not running in Microsoft Teams - this page is the tab's " +
              "configuration dialog in Teams. The link shows the tab page.",
        kind: "warning",
      };
      update();
      return;
    }
    inTeams = true;
    var context = info.context;
    setTheme(context.app && context.app.theme);
    z2ui5tm.onThemeChange(setTheme);
    // configuring an existing tab: Teams hands back its entityId
    var saved = context.page && context.page.id;
    if (saved && CLASS_NAME.test(String(saved).toUpperCase())) {
      appInput.value = String(saved).toUpperCase();
    }
    teams.pages.config.registerOnSaveHandler(onSave);
    update();
  });
})();
