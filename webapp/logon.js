// The logon of a host page that is shown in a frame - the same file in
// embed-teams and embed-excel.
//
// In a frame the SAP logon cannot happen where the app runs: a SAML identity
// provider refuses to be framed, and the frame cannot send the user anywhere
// else. So the page asks first whether the abap2UI5 service has a session
// (probe), and when it has none, lets the user sign in in a top-level window
// the host opens (Teams: authentication.authenticate, Office: the dialog API,
// a browser: window.open) - where every logon works as in a browser tab. The
// window shows auth.html, served behind the SAP logon, which reports back as
// soon as it is there.
//
// The session the window got is a cookie of the SAP system. In the frame it
// is a third-party cookie: where the browser keeps those from the frame
// (Safari, the WKWebView of the Mac), the Storage Access API hands them over
// - after one more click, which the API insists on.
//
// window.z2ui5Logon:
//   path(value, fallback)  value when it is a path on this origin, else the
//                          fallback - nothing from outside is ever opened
//   withSap(path)          the path with sap-client and sap-language of this
//                          page's URL - the logon is the one of that client
//   probe(endpoint)        a promise of
//                            "session"  the service answered: signed in
//                            "logon"    it asked for a logon (401, a redirect,
//                                       a logon page)
//                            "unknown"  anything else - the app is started
//                                       and reports what is wrong itself
//   ensure(options)        a promise of "session" or "unknown", settled once
//                          the app can start. options:
//                            endpoint   the abap2UI5 service (a path)
//                            logonUrl   auth.html behind the logon (absolute)
//                            open(url)  opens the window, a promise settled
//                                       when it is gone - however it ended
//                            ask(text, button)  shows the text and a button,
//                                       a promise settled by the click
//                            done( )    takes the text away again
//   openWindow(url)        open( ) for a plain browser tab
//
// A plain script, not a UI5 module: auth.html has no UI5. Nothing newer than
// ES2017 here.
(function () {
  "use strict";
  var PROBE_TIMEOUT_MS = 15000;
  var WINDOW_POLL_MS = 500;

  function path(value, fallback) {
    var text = String(value || "").trim();
    if (!/^\/(?![/\\])[^\\\s]*$/.test(text)) return fallback;
    try {
      var url = new URL(text, window.location.origin);
      if (url.origin !== window.location.origin) return fallback;
      return url.pathname + url.search;
    } catch (error) {
      return fallback;
    }
  }

  function withSap(target) {
    var own = new URLSearchParams(window.location.search);
    var url = new URL(target, window.location.origin);
    ["sap-client", "sap-language"].forEach(function (name) {
      var value = own.get(name);
      if (value && !url.searchParams.has(name)) {
        url.searchParams.set(name, value);
      }
    });
    return url.pathname + url.search;
  }

  // A HEAD: abap2UI5 answers it with an empty 200 and runs no app for it.
  // redirect manual - a logon redirect must not be followed to an identity
  // provider (it would fail there as a cross-origin request and tell
  // nothing). X-Requested-With asks the system for a plain 401 instead of a
  // logon dialog of the browser.
  function probe(endpoint) {
    var request = fetch(endpoint, {
      method: "HEAD",
      credentials: "same-origin",
      redirect: "manual",
      cache: "no-store",
      headers: { "X-Requested-With": "XMLHttpRequest" },
    }).then(
      function (response) {
        if (response.type === "opaqueredirect") return "logon";
        if (response.status === 401) return "logon";
        if (response.status >= 300 && response.status < 400) return "logon";
        if (!response.ok) return "unknown";
        var type = response.headers.get("content-type") || "";
        // a logon page of the system instead of the service's own answer
        return /text\/html/i.test(type) ? "logon" : "session";
      },
      function () {
        return "unknown";
      },
    );
    var timeout = new Promise(function (resolve) {
      setTimeout(function () {
        resolve("unknown");
      }, PROBE_TIMEOUT_MS);
    });
    return Promise.race([request, timeout]);
  }

  // The cookies of this origin for a frame the browser keeps them from. Only
  // from a click; false where the API is not there or the browser says no.
  function storageAccess() {
    if (typeof document.requestStorageAccess !== "function") {
      return Promise.resolve(false);
    }
    try {
      return document.requestStorageAccess().then(
        function () {
          return true;
        },
        function () {
          return false;
        },
      );
    } catch (error) {
      return Promise.resolve(false);
    }
  }

  function framed() {
    try {
      return window.self !== window.top;
    } catch (error) {
      return true;
    }
  }

  function openWindow(url) {
    return new Promise(function (resolve) {
      var opened = window.open(url, "_blank", "width=600,height=640");
      if (!opened) {
        resolve();
        return;
      }
      var timer = setInterval(function () {
        if (!opened.closed) return;
        clearInterval(timer);
        resolve();
      }, WINDOW_POLL_MS);
    });
  }

  function ensure(options) {
    var canAskBrowser =
      framed() && typeof document.requestStorageAccess === "function";

    // the window is opened in the click itself - a browser blocks a window
    // that opens later
    function signIn(text) {
      return options
        .ask(text, "Sign in")
        .then(function () {
          return options.open(options.logonUrl).then(
            function () {},
            function () {},
          );
        })
        .then(function () {
          return probe(options.endpoint);
        })
        .then(function (state) {
          if (state !== "logon") return state;
          if (!canAskBrowser) {
            return signIn(
              "The sign-in did not reach this page - the browser may " +
                "block the cookies of the SAP system here. Try again.",
            );
          }
          return handOver();
        });
    }

    function handOver() {
      return options
        .ask(
          "Signed in? Let this page use the session of the SAP system.",
          "Continue",
        )
        .then(storageAccess)
        .then(function () {
          return probe(options.endpoint);
        })
        .then(function (state) {
          if (state !== "logon") return state;
          return signIn(
            "The session of the SAP system did not reach this page - " +
              "sign in again, or allow its cookies in the browser.",
          );
        });
    }

    return probe(options.endpoint).then(function (state) {
      if (state !== "logon") return state;
      return signIn("You are not signed in to the SAP system.").then(
        function (result) {
          options.done();
          return result;
        },
      );
    });
  }

  window.z2ui5Logon = {
    path: path,
    withSap: withSap,
    probe: probe,
    ensure: ensure,
    openWindow: openWindow,
  };
})();
