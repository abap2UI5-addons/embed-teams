// The logon page (auth.html): the tab page opens it in a top-level window
// when the abap2UI5 service has no session (host.js, logon.js).
//
// The page is meant to be served BEHIND the SAP logon: the window then shows
// the system's logon first - SAML, Kerberos, a password, whatever the node
// asks for, as in a browser tab - and this page only once the user is signed
// in. It checks the session and tells Teams
// (authentication.notifySuccess), which closes the window; the tab page then
// starts the app.
//
// Served WITHOUT a logon (the copy next to an anonymous tab page), it finds
// no session and offers the abap2UI5 service itself as the logon: the user
// signs in there and closes the window by hand - the tab page asks the
// service again whenever the window is gone.
//
// URL parameters: endpoint, the abap2UI5 service on this server (default
// /sap/bc/z2ui5); sap-client and sap-language go along.
(function () {
  "use strict";
  var DEFAULT_ENDPOINT = "/sap/bc/z2ui5";
  var logon = window.z2ui5Logon;
  var z2ui5tm = window.z2ui5tm;
  var status = document.getElementById("z2ui5tm-auth-status");
  var open = document.getElementById("z2ui5tm-auth-open");
  var link = document.getElementById("z2ui5tm-auth-link");

  function setStatus(text, kind) {
    status.textContent = text;
    status.className = "z2ui5tmConfigStatus z2ui5tmConfigStatus-" + kind;
  }

  if (!logon) {
    setStatus("The page could not load its scripts.", "error");
    return;
  }
  var endpoint = logon.withSap(
    logon.path(
      new URLSearchParams(window.location.search).get("endpoint"),
      DEFAULT_ENDPOINT,
    ),
  );
  var ready = z2ui5tm
    ? z2ui5tm.ready
    : Promise.resolve({ status: "missing", context: null });

  Promise.all([ready, logon.probe(endpoint)]).then(function (answers) {
    var info = answers[0];
    var state = answers[1];
    if (state === "logon") {
      setStatus(
        "This page is not behind the logon of the SAP system. Sign in on " +
          "the page below and close this window afterwards.",
        "warning",
      );
      link.href = endpoint;
      open.hidden = false;
      return;
    }
    setStatus(
      "Signed in to the SAP system - you can close this window.",
      "info",
    );
    if (info.status === "teams") {
      window.microsoftTeams.authentication.notifySuccess("session");
    }
  });
})();
