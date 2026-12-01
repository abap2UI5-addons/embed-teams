// The app package generator (scripts/manifest.mjs) and what it writes,
// without a network: the manifest is valid against the schema copy in
// Microsoft's manifest library (@microsoft/app-manifest), the URLs and ids
// are the ones the pages and Teams need, the icons are what Teams asks for,
// the zip unpacks to the three files, and the options are checked. The
// published schema (online) is checked in CI - .github/workflows/check-teams.yaml,
// job manifest.
import { test } from "node:test";
import assert from "node:assert/strict";
import { existsSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { createRequire } from "node:module";
import { inflateRawSync, inflateSync } from "node:zlib";
import {
  buildManifest,
  buildPackage,
  encodePng,
  parseArgs,
  stableId,
  DEFAULTS,
  ICONS,
  MANIFEST_VERSION,
  PERSONAL_TAB_ID,
  SCHEMA_URL,
} from "../scripts/manifest.mjs";

const require = createRequire(import.meta.url);
const { ManifestUtil } = require("@microsoft/app-manifest");
const schemaDir = join(
  dirname(require.resolve("@microsoft/app-manifest/package.json")),
  "build",
  "json-schemas",
  "teams",
  `v${MANIFEST_VERSION}`,
);
const schema = require(join(schemaDir, "MicrosoftTeams.schema.json"));

const HOST = "https://my.sap.example";
const build = (args) => buildManifest(parseArgs(args));

// a PNG of the generator (8-bit RGBA, filter 0) -> { width, height, pixels }
function decodePng(buffer) {
  let offset = 8;
  let width = 0;
  let height = 0;
  const idat = [];
  while (offset < buffer.length) {
    const length = buffer.readUInt32BE(offset);
    const type = buffer.toString("ascii", offset + 4, offset + 8);
    const data = buffer.subarray(offset + 8, offset + 8 + length);
    if (type === "IHDR") {
      width = data.readUInt32BE(0);
      height = data.readUInt32BE(4);
      assert.equal(data[8], 8, "bit depth");
      assert.equal(data[9], 6, "RGBA");
    } else if (type === "IDAT") idat.push(data);
    offset += 12 + length;
  }
  const raw = inflateSync(Buffer.concat(idat));
  const pixels = [];
  for (let y = 0; y < height; y += 1) {
    const row = y * (width * 4 + 1);
    assert.equal(raw[row], 0, "filter none");
    for (let x = 0; x < width; x += 1) {
      pixels.push([...raw.subarray(row + 1 + x * 4, row + 5 + x * 4)]);
    }
  }
  return { width, height, pixels };
}

// the entries of a zip, read through its central directory
function unzip(buffer) {
  const end = buffer.lastIndexOf(Buffer.from([0x50, 0x4b, 0x05, 0x06]));
  assert.ok(end >= 0, "end of central directory");
  const count = buffer.readUInt16LE(end + 10);
  let p = buffer.readUInt32LE(end + 16);
  const entries = new Map();
  for (let i = 0; i < count; i += 1) {
    assert.equal(buffer.readUInt32LE(p), 0x02014b50);
    const method = buffer.readUInt16LE(p + 10);
    const size = buffer.readUInt32LE(p + 20);
    const nameLength = buffer.readUInt16LE(p + 28);
    const extra = buffer.readUInt16LE(p + 30);
    const comment = buffer.readUInt16LE(p + 32);
    const local = buffer.readUInt32LE(p + 42);
    const name = buffer.toString("utf8", p + 46, p + 46 + nameLength);
    const localName = buffer.readUInt16LE(local + 26);
    const localExtra = buffer.readUInt16LE(local + 28);
    const start = local + 30 + localName + localExtra;
    const packed = buffer.subarray(start, start + size);
    entries.set(name, method === 8 ? inflateRawSync(packed) : packed);
    p += 46 + nameLength + extra + comment;
  }
  return entries;
}

test("the schema copy is the version the manifest names", () => {
  assert.ok(
    existsSync(schemaDir),
    `@microsoft/app-manifest has no ${schemaDir}`,
  );
  assert.equal(schema.properties.manifestVersion.const, MANIFEST_VERSION);
  assert.equal(
    SCHEMA_URL,
    `https://developer.microsoft.com/json-schemas/teams/v${MANIFEST_VERSION}/MicrosoftTeams.schema.json`,
  );
});

test("writes a manifest valid against Microsoft's schema", async () => {
  for (const args of [
    ["--host", HOST],
    [
      "--host",
      HOST,
      "--client",
      "100",
      "--language",
      "DE",
      "--themes",
      "sap_fiori_3,sap_fiori_3_dark,sap_fiori_3_hcb",
      "--valid-domain",
      "*.idp.example",
      "--entra-app-id",
      "0b6b3f0e-4b8e-4d2a-9d55-2f0a8f3c1e11",
      "--param",
      "plant=1000",
    ],
  ]) {
    const { manifest, json } = build(args);
    assert.deepEqual(JSON.parse(json), manifest);
    const problems = await ManifestUtil.validateManifestAgainstSchema(
      manifest,
      schema,
    );
    assert.deepEqual(problems, [], args.join(" "));
  }
});

test("the personal tab and the configurable tab point at the BSP", () => {
  const { manifest, values } = build([
    "--host",
    HOST,
    "--app",
    "z2ui5_cl_tm_demo",
    "--client",
    "100",
  ]);
  const page = `${HOST}/sap/bc/ui5_ui5/sap/z2ui5_tm`;
  const [tab] = manifest.staticTabs;
  assert.equal(tab.entityId, PERSONAL_TAB_ID);
  assert.deepEqual(tab.scopes, ["personal"]);
  assert.equal(
    tab.contentUrl,
    `${page}/index.html?app=Z2UI5_CL_TM_DEMO&sap-client=100`,
  );
  assert.equal(tab.websiteUrl, tab.contentUrl);
  assert.equal(values.contentUrl, tab.contentUrl);
  const [config] = manifest.configurableTabs;
  assert.equal(
    config.configurationUrl,
    `${page}/config.html?app=Z2UI5_CL_TM_DEMO&sap-client=100`,
  );
  assert.deepEqual(config.scopes, ["team", "groupChat"]);
  assert.ok(config.context.includes("channelTab"));
  assert.ok(config.context.includes("privateChatTab"));
  assert.equal(config.canUpdateConfiguration, true);
  // the SAP host is the one domain - both pages and the service are on it
  assert.deepEqual(manifest.validDomains, ["my.sap.example"]);
  assert.equal(manifest.webApplicationInfo, undefined);
  assert.equal(manifest.showLoadingIndicator, false);
  assert.deepEqual(manifest.icons, {
    color: "color.png",
    outline: "outline.png",
  });
});

test("the id is stable for a target and differs between targets", () => {
  const a = build(["--host", HOST]).values.id;
  assert.equal(build(["--host", HOST]).values.id, a);
  assert.notEqual(
    build(["--host", HOST, "--app", "Z2UI5_CL_OTHER"]).values.id,
    a,
  );
  assert.notEqual(build(["--host", "https://other.example"]).values.id, a);
  assert.match(
    a,
    /^[0-9a-f]{8}-[0-9a-f]{4}-5[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/,
  );
  assert.equal(stableId("x"), stableId("x"));
  const given = "0b6b3f0e-4b8e-4d2a-9d55-2f0a8f3c1e11";
  assert.equal(build(["--host", HOST, "--id", given]).manifest.id, given);
});

test("parameters reach both pages, escaped", () => {
  const { manifest } = build([
    "--host",
    "https://my.sap.example:8443",
    "--themes",
    "sap_fiori_3, sap_fiori_3_dark ,sap_fiori_3_hcb",
    "--language",
    "DE",
    "--endpoint",
    "/sap/bc/z2ui5_custom",
    "--logon",
    "/sap/bc/bsp/sap/z2ui5_tm/auth.html",
    "--param",
    "plant=1000",
    "--param",
    "note=a&b <c>",
    "--valid-domain",
    "IDP.example",
  ]);
  for (const href of [
    manifest.staticTabs[0].contentUrl,
    manifest.configurableTabs[0].configurationUrl,
  ]) {
    const url = new URL(href);
    assert.equal(url.searchParams.get("app"), DEFAULTS.app);
    assert.equal(
      url.searchParams.get("themes"),
      "sap_fiori_3,sap_fiori_3_dark,sap_fiori_3_hcb",
    );
    assert.equal(url.searchParams.get("sap-language"), "DE");
    assert.equal(url.searchParams.get("endpoint"), "/sap/bc/z2ui5_custom");
    assert.equal(
      url.searchParams.get("logon"),
      "/sap/bc/bsp/sap/z2ui5_tm/auth.html",
    );
    assert.equal(url.searchParams.get("plant"), "1000");
    assert.equal(url.searchParams.get("note"), "a&b <c>");
  }
  assert.deepEqual(manifest.validDomains, [
    "my.sap.example:8443",
    "idp.example",
  ]);
});

test("single sign-on: webApplicationInfo for the Entra app", () => {
  const entra = "0b6b3f0e-4b8e-4d2a-9d55-2f0a8f3c1e11";
  assert.deepEqual(
    build(["--host", HOST, "--entra-app-id", entra]).manifest
      .webApplicationInfo,
    { id: entra, resource: `api://my.sap.example/${entra}` },
  );
  assert.deepEqual(
    build([
      "--host",
      HOST,
      "--entra-app-id",
      entra,
      "--entra-resource",
      "api://sso.example/x",
    ]).manifest.webApplicationInfo,
    { id: entra, resource: "api://sso.example/x" },
  );
});

test("refuses what Teams or the host page would refuse", () => {
  const bad = [
    [[], /--host is required/],
    [["--host", "http://my.sap.example"], /not https/],
    [["--host", "https://my.sap.example/sap"], /origin only/],
    [["--host", HOST, "--app", "zcl bad"], /no ABAP class name/],
    [["--host", HOST, "--path", "sap/x.html"], /no absolute path/],
    [["--host", HOST, "--path", "//evil.example/x.html"], /no absolute path/],
    [["--host", HOST, "--path", "/sap/bc/x/"], /no page/],
    [["--host", HOST, "--client", "1"], /no client/],
    [["--host", HOST, "--logon", "https://idp.example/"], /no absolute path/],
    [["--host", HOST, "--logon", "/sap/bc/z2ui5"], /no page/],
    [["--host", HOST, "--param", "logon=/x.html"], /are taken/],
    [["--host", HOST, "--app", "A".repeat(31)], /no ABAP class name/],
    [["--host", HOST, "--themes", "sap_horizon"], /three themes/],
    [["--host", HOST, "--themes", "a,b,C-1"], /three themes/],
    [["--host", HOST, "--id", "nope"], /no GUID/],
    [["--host", HOST, "--version", "1.0.0.0"], /not x.y.z/],
    [["--host", HOST, "--param", "app=X"], /are taken/],
    [["--host", HOST, "--param", "teams_upn=x"], /are taken/],
    [["--host", HOST, "--valid-domain", "https://idp.example"], /no domain/],
    [["--host", HOST, "--entra-app-id", "nope"], /no GUID/],
    [["--host", HOST, "--entra-resource", "api://x/y"], /needs --entra-app-id/],
    [["--host", HOST, "--accent-color", "blue"], /#RRGGBB/],
    [["--host", HOST, "--privacy-url", "http://x.example"], /not https/],
    [["--host", HOST, "--name", "x".repeat(31)], /1 to 30/],
    [["--host", HOST, "--description", "x".repeat(81)], /1 to 80/],
    [["--host", HOST, "--developer", "x".repeat(33)], /1 to 32/],
    [["--host", HOST, "--bogus", "1"], /unknown option/],
  ];
  for (const [args, message] of bad) {
    assert.throws(() => build(args), message, args.join(" "));
  }
});

test("the generated icons: 192x192 in colour, 32x32 white on transparent", () => {
  const { icons } = build(["--host", HOST, "--accent-color", "#123456"]);
  const color = decodePng(icons[ICONS.color.file]);
  assert.equal(color.width, 192);
  assert.equal(color.height, 192);
  assert.ok(
    color.pixels.every((p) => p[3] === 255),
    "opaque",
  );
  assert.deepEqual(color.pixels[0], [0x12, 0x34, 0x56, 255]);
  assert.ok(color.pixels.some((p) => p.join() === "255,255,255,255"));

  const outline = decodePng(icons[ICONS.outline.file]);
  assert.equal(outline.width, 32);
  assert.equal(outline.height, 32);
  // Teams: the outline icon is white, the rest transparent
  for (const p of outline.pixels) {
    assert.ok(
      p.join() === "255,255,255,255" || p[3] === 0,
      `outline pixel ${p.join()}`,
    );
  }
  assert.ok(outline.pixels.some((p) => p[3] === 255));
  assert.ok(outline.pixels.some((p) => p[3] === 0));
});

test("icons of your own are checked for their size", () => {
  const dir = mkdtempSync(join(tmpdir(), "z2ui5tm-icons-"));
  try {
    const own = join(dir, "own.png");
    writeFileSync(
      own,
      encodePng(192, () => [1, 2, 3, 255]),
    );
    const { icons } = build(["--host", HOST, "--color-icon", own]);
    assert.deepEqual(decodePng(icons["color.png"]).pixels[0], [1, 2, 3, 255]);
    assert.throws(
      () => build(["--host", HOST, "--outline-icon", own]),
      /192x192 - Teams takes 32x32/,
    );
    const text = join(dir, "x.png");
    writeFileSync(text, "no png");
    assert.throws(
      () => build(["--host", HOST, "--color-icon", text]),
      /is no PNG/,
    );
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test("the app package: manifest.json and the icons at the root of the zip", () => {
  const built = build(["--host", HOST]);
  const packed = buildPackage(built);
  const entries = unzip(packed);
  assert.deepEqual(
    [...entries.keys()],
    ["manifest.json", "color.png", "outline.png"],
  );
  assert.equal(entries.get("manifest.json").toString("utf8"), built.json);
  assert.ok(entries.get("color.png").equals(built.icons["color.png"]));
  assert.ok(entries.get("outline.png").equals(built.icons["outline.png"]));
  // the same input gives the same bytes
  assert.ok(buildPackage(build(["--host", HOST])).equals(packed));
});

test("defaults are the BSP of this repository and the demo app", () => {
  const { manifest } = build(["--host", HOST]);
  assert.equal(
    manifest.staticTabs[0].contentUrl,
    `${HOST}${DEFAULTS.path}?app=${DEFAULTS.app}`,
  );
  assert.equal(manifest.version, "1.0.0");
  assert.equal(manifest.manifestVersion, MANIFEST_VERSION);
});
