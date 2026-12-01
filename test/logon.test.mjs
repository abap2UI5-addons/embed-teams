// webapp/logon.js in a sandbox: what it takes for a path, how it reads the
// answer of the abap2UI5 service, and the order of the logon - the window
// in the click, the Storage Access API only in a frame and only after it.
// The file is the same in embed-teams and embed-excel, and so is this test.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import vm from "node:vm";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const SOURCE = readFileSync(join(root, "webapp", "logon.js"), "utf8");
const ORIGIN = "https://sap.example";

// answers: what fetch gives, one per call (the last one repeats) - a
// response, or an Error for a request that failed
function load({ answers = [], framed = false, storage, search = "" } = {}) {
  const calls = [];
  const window = { location: { origin: ORIGIN, search } };
  window.self = window;
  window.top = framed ? {} : window;
  const document = {};
  if (storage) {
    document.requestStorageAccess = () => {
      calls.push("requestStorageAccess");
      return storage === "granted"
        ? Promise.resolve()
        : Promise.reject(new Error("denied"));
    };
  }
  let n = 0;
  const fetch = (url, init) => {
    calls.push(`${init.method} ${url}`);
    const answer = answers[Math.min(n++, answers.length - 1)];
    return answer instanceof Error
      ? Promise.reject(answer)
      : Promise.resolve(answer);
  };
  vm.runInNewContext(SOURCE, {
    window,
    document,
    fetch,
    URL,
    URLSearchParams,
    Promise,
    setTimeout: (fn, ms) => setTimeout(fn, ms).unref(),
    setInterval,
    clearInterval,
  });
  return { logon: window.z2ui5Logon, calls };
}

const response = (status, type = "application/json", kind = "basic") => ({
  status,
  ok: status >= 200 && status < 300,
  type: kind,
  headers: { get: () => type },
});
const SESSION = response(200);
const LOGON = response(401, "text/plain");

test("path: a path on this origin, or the fallback", () => {
  const { logon } = load();
  assert.equal(logon.path("/sap/bc/z2ui5", "/x"), "/sap/bc/z2ui5");
  assert.equal(logon.path("/a/auth.html?b=1", "/x"), "/a/auth.html?b=1");
  for (const bad of [
    "",
    null,
    "auth.html",
    "//evil.example/auth.html",
    "/\\evil.example",
    "https://evil.example/auth.html",
    "javascript:alert(1)",
    "/a b",
  ]) {
    assert.equal(logon.path(bad, "/x"), "/x", String(bad));
  }
});

test("withSap: the client and the language of the page go along", () => {
  const { logon } = load({ search: "?app=A&sap-client=100&sap-language=DE" });
  assert.equal(
    logon.withSap("/sap/bc/z2ui5"),
    "/sap/bc/z2ui5?sap-client=100&sap-language=DE",
  );
  assert.equal(
    logon.withSap("/a/auth.html?sap-client=200"),
    "/a/auth.html?sap-client=200&sap-language=DE",
  );
  assert.equal(load().logon.withSap("/sap/bc/z2ui5"), "/sap/bc/z2ui5");
});

test("probe: a session, a logon, or something else", async () => {
  const probe = (answer) =>
    load({ answers: [answer] }).logon.probe("/sap/bc/z2ui5");
  assert.equal(await probe(SESSION), "session");
  assert.equal(await probe(LOGON), "logon");
  assert.equal(await probe(response(0, "", "opaqueredirect")), "logon");
  assert.equal(await probe(response(302)), "logon");
  // the system's logon page, answered with 200
  assert.equal(await probe(response(200, "text/html; charset=utf-8")), "logon");
  // not a logon: the app starts and reports it itself
  assert.equal(await probe(response(403, "text/plain")), "unknown");
  assert.equal(await probe(response(500, "text/plain")), "unknown");
  assert.equal(await probe(new Error("network")), "unknown");

  const { logon, calls } = load({ answers: [SESSION] });
  await logon.probe("/sap/bc/z2ui5?sap-client=100");
  assert.deepEqual(calls, ["HEAD /sap/bc/z2ui5?sap-client=100"]);
});

// ensure( ) with a user who clicks every button at once
function run(setup) {
  const loaded = load(setup);
  const asked = [];
  const opened = [];
  let done = 0;
  const result = loaded.logon.ensure({
    endpoint: "/sap/bc/z2ui5",
    logonUrl: `${ORIGIN}/auth.html`,
    open: (url) => {
      opened.push(url);
      return setup.cancel
        ? Promise.reject(new Error("CancelledByUser"))
        : Promise.resolve("session");
    },
    ask: (text, button) => {
      asked.push(button);
      if (asked.length > 6) return new Promise(() => {});
      return Promise.resolve();
    },
    done: () => {
      done += 1;
    },
  });
  return { result, asked, opened, calls: loaded.calls, done: () => done };
}

test("ensure: a session - nothing is asked", async () => {
  const flow = run({ answers: [SESSION] });
  assert.equal(await flow.result, "session");
  assert.deepEqual(flow.asked, []);
  assert.deepEqual(flow.opened, []);
});

test("ensure: an unknown answer starts the app as well", async () => {
  const flow = run({ answers: [new Error("network")] });
  assert.equal(await flow.result, "unknown");
  assert.deepEqual(flow.asked, []);
});

test("ensure: no session - Sign in, the window, the session", async () => {
  for (const cancel of [false, true]) {
    // a window closed by hand counts as well: the service is asked again
    const flow = run({ answers: [LOGON, SESSION], cancel });
    assert.equal(await flow.result, "session");
    assert.deepEqual(flow.asked, ["Sign in"]);
    assert.deepEqual(flow.opened, [`${ORIGIN}/auth.html`]);
    assert.equal(flow.done(), 1);
  }
});

test("ensure: in a frame without the cookies - Continue asks the browser", async () => {
  const flow = run({
    answers: [LOGON, LOGON, SESSION],
    framed: true,
    storage: "granted",
  });
  assert.equal(await flow.result, "session");
  assert.deepEqual(flow.asked, ["Sign in", "Continue"]);
  assert.deepEqual(flow.calls, [
    "HEAD /sap/bc/z2ui5",
    "HEAD /sap/bc/z2ui5",
    "requestStorageAccess",
    "HEAD /sap/bc/z2ui5",
  ]);
});

test("ensure: the browser is not asked outside a frame, nor before the window", async () => {
  const top = run({
    answers: [LOGON, LOGON, SESSION],
    storage: "granted",
  });
  assert.equal(await top.result, "session");
  assert.deepEqual(top.asked, ["Sign in", "Sign in"]);
  assert.ok(!top.calls.includes("requestStorageAccess"));

  const denied = run({
    answers: [LOGON, LOGON, LOGON, SESSION],
    framed: true,
    storage: "denied",
  });
  assert.equal(await denied.result, "session");
  assert.deepEqual(denied.asked, ["Sign in", "Continue", "Sign in"]);
});
