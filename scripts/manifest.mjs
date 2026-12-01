#!/usr/bin/env node
// Writes the Teams app package for one SAP system - manifest.json, the two
// icons and the zip Teams takes:
//
//   npm run manifest -- --host https://my.sap.example
//   npm run manifest -- --host https://my.sap.example \
//     --path /sap/bc/ui5_ui5/sap/z2ui5_tm/index.html --app Z2UI5_CL_MY_APP \
//     --client 100 --out appPackage
//
// writes appPackage/manifest.json, appPackage/color.png,
// appPackage/outline.png and appPackage.zip (the three files at the root of
// the zip - the package to upload). --out - writes manifest.json to stdout
// only.
//
// Options (README, "The manifest"):
//   --host <origin>          the SAP system as the users' Teams reaches it -
//                            https, no path (required)
//   --path <path>            the tab page on it
//                            (default /sap/bc/ui5_ui5/sap/z2ui5_tm/index.html);
//                            the configuration page is config.html next to it
//   --app <class>            the abap2UI5 app of the personal tab, and the
//                            one the configuration page suggests
//                            (default Z2UI5_CL_TM_DEMO)
//   --endpoint <path>        the abap2UI5 service, when not /sap/bc/z2ui5
//   --logon <path>           the logon page on the system, when it is not
//                            auth.html next to the tab page - the copy of it
//                            behind the SAP logon (README, "Authentication")
//   --client <nnn>           sap-client for the pages
//   --language <xx>          sap-language for the pages
//   --themes <d,k,c>         the UI5 themes for Teams' default, dark and
//                            contrast theme (default sap_horizon,
//                            sap_horizon_dark, sap_horizon_hcb; below UI5
//                            1.102 sap_fiori_3,sap_fiori_3_dark,sap_fiori_3_hcb)
//   --param <name=value>     a startup parameter for the app (repeatable)
//   --valid-domain <domain>  one more domain the tab may navigate to
//                            (repeatable; validDomains)
//   --entra-app-id <guid>    the Microsoft Entra app for single sign-on
//                            (webApplicationInfo.id) - README, "Authentication"
//   --entra-resource <uri>   its Application ID URI
//                            (default api://<host>/<entra-app-id>)
//   --id <guid>              the Teams app id (default: derived from host,
//                            path and app, so a package written again keeps it)
//   --version <x.y.z>        (default 1.0.0) - raise it with every change of
//                            an uploaded package
//   --name, --full-name, --description, --full-description, --tab-name,
//   --developer, --website-url, --privacy-url, --terms-url, --accent-color
//                            what users and admins see
//   --color-icon <png>       a 192x192 PNG instead of the generated one
//   --outline-icon <png>     a 32x32 PNG, white on transparent, instead of
//                            the generated one
//   --out <dir>              (default appPackage; - writes manifest.json to
//                            stdout)

import { createHash } from "node:crypto";
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { crc32, deflateRawSync, deflateSync } from "node:zlib";

// The manifest schema the package is written for. The newest one that
// Microsoft's own manifest library (@microsoft/app-manifest, the validator
// of the Teams Toolkit) carries offline - npm test validates against that
// copy, CI against the published schema. Every Teams client that runs
// TeamsJS 2.x takes it; 1.13 or later is what Outlook and the Microsoft 365
// app need to show a tab at all.
export const MANIFEST_VERSION = "1.30";
export const SCHEMA_URL = `https://developer.microsoft.com/json-schemas/teams/v${MANIFEST_VERSION}/MicrosoftTeams.schema.json`;

export const DEFAULTS = {
  path: "/sap/bc/ui5_ui5/sap/z2ui5_tm/index.html",
  app: "Z2UI5_CL_TM_DEMO",
  version: "1.0.0",
  name: "abap2UI5",
  fullName: "abap2UI5 apps of your SAP system",
  description: "abap2UI5 apps of your SAP system in Teams.",
  fullDescription:
    "Shows an abap2UI5 app of your SAP system as a tab in Microsoft Teams - " +
    "as a personal app, or as a tab in a channel or a chat, with the app " +
    "picked when the tab is added. The app runs on the SAP system and " +
    "follows the Teams theme.",
  tabName: "abap2UI5",
  developer: "abap2UI5",
  websiteUrl: "https://github.com/abap2UI5-addons/embed-teams",
  privacyUrl: "https://github.com/abap2UI5-addons/embed-teams#privacy",
  termsUrl: "https://github.com/abap2UI5-addons/embed-teams#terms-of-use",
  accentColor: "#0A6ED1",
  out: "appPackage",
};

// the static tab's entityId - Teams hands it to the page as page.id
export const PERSONAL_TAB_ID = "z2ui5";
export const ICONS = {
  color: { file: "color.png", size: 192 },
  outline: { file: "outline.png", size: 32 },
};

const CLASS_NAME = /^(?=.{1,30}$)(\/[A-Z0-9_]{1,10}\/)?[A-Z0-9_]{1,30}$/;
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const SEMVER = /^\d{1,5}\.\d{1,5}\.\d{1,5}$/;
const THEME = /^[a-z][a-z0-9_]{0,39}$/;
const DOMAIN =
  /^(\*\.)?([a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?\.)*[a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?(:\d{1,5})?$/;
// the length limits of the manifest schema
const LIMITS = {
  name: 30,
  fullName: 100,
  description: 80,
  fullDescription: 4000,
  tabName: 128,
  developer: 32,
};

const MULTI = new Set(["param", "valid-domain"]);
const KNOWN = new Set([
  "host",
  "path",
  "app",
  "endpoint",
  "logon",
  "client",
  "language",
  "themes",
  "param",
  "valid-domain",
  "entra-app-id",
  "entra-resource",
  "id",
  "version",
  "name",
  "full-name",
  "description",
  "full-description",
  "tab-name",
  "developer",
  "website-url",
  "privacy-url",
  "terms-url",
  "accent-color",
  "color-icon",
  "outline-icon",
  "out",
]);

export function parseArgs(argv) {
  const opts = { param: [], "valid-domain": [] };
  for (let i = 0; i < argv.length; i += 1) {
    const a = argv[i];
    if (!a.startsWith("--")) throw new Error(`unexpected argument '${a}'`);
    let name = a.slice(2);
    let value;
    const eq = name.indexOf("=");
    if (eq >= 0) {
      value = name.slice(eq + 1);
      name = name.slice(0, eq);
    } else {
      value = argv[i + 1];
      i += 1;
    }
    if (!KNOWN.has(name)) throw new Error(`unknown option --${name}`);
    if (value === undefined) throw new Error(`--${name} needs a value`);
    if (MULTI.has(name)) opts[name].push(value);
    else opts[name] = value;
  }
  return opts;
}

function httpsOrigin(value, what) {
  let url;
  try {
    url = new URL(value);
  } catch {
    throw new Error(`${what} '${value}' is no URL`);
  }
  if (url.protocol !== "https:") {
    throw new Error(
      `${what} '${value}' is not https - Teams loads tabs over https only`,
    );
  }
  if ((url.pathname !== "/" && url.pathname !== "") || url.search || url.hash) {
    throw new Error(`${what} '${value}' carries a path - give the origin only`);
  }
  return url;
}

function httpsUrl(value, what) {
  let url;
  try {
    url = new URL(value);
  } catch {
    throw new Error(`${what} '${value}' is no URL`);
  }
  if (url.protocol !== "https:")
    throw new Error(`${what} '${value}' is not https`);
  return url.href;
}

function absolutePath(value, what) {
  if (
    !value.startsWith("/") ||
    value.startsWith("//") ||
    /[?#\s]/.test(value)
  ) {
    throw new Error(`${what} '${value}' is no absolute path (without query)`);
  }
  return value;
}

function limit(value, max, what) {
  if (!value || value.length > max) {
    throw new Error(`${what} must have 1 to ${max} characters`);
  }
  return value;
}

// A stable id for a stable target: the same host, page and app give the
// same Teams app, so a package written again updates the uploaded one
// instead of adding a second. Shaped as a version 5 UUID.
export function stableId(seed) {
  const h = createHash("sha1")
    .update(`abap2UI5-addons/embed-teams:${seed}`)
    .digest("hex")
    .split("");
  h[12] = "5";
  h[16] = ((parseInt(h[16], 16) & 0x3) | 0x8).toString(16);
  const s = h.join("");
  return `${s.slice(0, 8)}-${s.slice(8, 12)}-${s.slice(12, 16)}-${s.slice(16, 20)}-${s.slice(20, 32)}`;
}

// --- PNG --------------------------------------------------------------------

function pngChunk(type, data) {
  const head = Buffer.alloc(8);
  head.writeUInt32BE(data.length, 0);
  head.write(type, 4, "ascii");
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(Buffer.concat([head.subarray(4), data])), 0);
  return Buffer.concat([head, data, crc]);
}

// size x size RGBA pixels (pixel(x, y) -> [r, g, b, a]) as a PNG
export function encodePng(size, pixel) {
  const raw = Buffer.alloc(size * (size * 4 + 1));
  for (let y = 0; y < size; y += 1) {
    const row = y * (size * 4 + 1);
    raw[row] = 0; // filter: none
    for (let x = 0; x < size; x += 1) {
      const [r, g, b, a] = pixel(x, y);
      raw.set([r, g, b, a], row + 1 + x * 4);
    }
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    pngChunk("IHDR", ihdr),
    pngChunk("IDAT", deflateSync(raw, { level: 9 })),
    pngChunk("IEND", Buffer.alloc(0)),
  ]);
}

// width and height of a PNG, or an error
export function pngSize(buffer, what) {
  const signature = "89504e470d0a1a0a";
  if (
    buffer.length < 24 ||
    buffer.subarray(0, 8).toString("hex") !== signature ||
    buffer.toString("ascii", 12, 16) !== "IHDR"
  ) {
    throw new Error(`${what} is no PNG`);
  }
  return { width: buffer.readUInt32BE(16), height: buffer.readUInt32BE(20) };
}

// The pictogram of both generated icons: a tab - a window with a title bar -
// in a square of `size` pixels; `inset` is the margin, `stroke` the line.
function tabShape(size, inset, stroke, bar) {
  const lo = inset;
  const hi = size - inset - 1;
  return (x, y) => {
    if (x < lo || x > hi || y < lo || y > hi) return false;
    const edge = x < lo + stroke || x > hi - stroke || y > hi - stroke;
    return edge || y < lo + bar;
  };
}

function hexColor(value) {
  const n = parseInt(value.slice(1), 16);
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
}

// color.png: the pictogram in white on the accent colour, 192x192
export function colorIcon(accent) {
  const [r, g, b] = hexColor(accent);
  const shape = tabShape(192, 44, 12, 30);
  return encodePng(192, (x, y) =>
    shape(x, y) ? [255, 255, 255, 255] : [r, g, b, 255],
  );
}

// outline.png: the pictogram in white on transparent, 32x32 - Teams' rule
// for the outline icon
export function outlineIcon() {
  const shape = tabShape(32, 4, 2, 6);
  return encodePng(32, (x, y) =>
    shape(x, y) ? [255, 255, 255, 255] : [0, 0, 0, 0],
  );
}

// --- ZIP --------------------------------------------------------------------

// files: [{ name, data }] -> a zip (deflate), every entry at the root and
// dated 1980-01-01, so the same input gives the same bytes
export function zip(files) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  for (const { name, data } of files) {
    const nameBytes = Buffer.from(name, "utf8");
    const packed = deflateRawSync(data, { level: 9 });
    const crc = crc32(data);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4); // version needed
    local.writeUInt16LE(0x0800, 6); // UTF-8 names
    local.writeUInt16LE(8, 8); // deflate
    local.writeUInt16LE(0, 10); // time
    local.writeUInt16LE(0x21, 12); // date 1980-01-01
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(packed.length, 18);
    local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    local.writeUInt16LE(0, 28);
    locals.push(local, nameBytes, packed);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4); // version made by
    central.writeUInt16LE(20, 6); // version needed
    central.writeUInt16LE(0x0800, 8);
    central.writeUInt16LE(8, 10);
    central.writeUInt16LE(0, 12);
    central.writeUInt16LE(0x21, 14);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(packed.length, 20);
    central.writeUInt32LE(data.length, 24);
    central.writeUInt16LE(nameBytes.length, 28);
    central.writeUInt32LE(offset, 42);
    centrals.push(central, nameBytes);
    offset += local.length + nameBytes.length + packed.length;
  }
  const directory = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(files.length, 8);
  end.writeUInt16LE(files.length, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, directory, end]);
}

// --- the manifest -----------------------------------------------------------

function readIcon(file, size, what) {
  let data;
  try {
    data = readFileSync(file);
  } catch {
    throw new Error(`${what} '${file}' cannot be read`);
  }
  const dim = pngSize(data, `${what} '${file}'`);
  if (dim.width !== size || dim.height !== size) {
    throw new Error(
      `${what} '${file}' is ${dim.width}x${dim.height} - Teams takes ${size}x${size}`,
    );
  }
  return data;
}

// options (as parseArgs returns them) -> { manifest, json, icons, values }
export function buildManifest(opts) {
  if (!opts.host)
    throw new Error("--host is required (https://<your SAP system>)");
  const host = httpsOrigin(opts.host, "--host");
  const path = absolutePath(opts.path || DEFAULTS.path, "--path");
  if (!path.endsWith(".html"))
    throw new Error(`--path '${path}' is no page (.html)`);
  const app = String(opts.app || DEFAULTS.app).toUpperCase();
  if (!CLASS_NAME.test(app))
    throw new Error(`--app '${app}' is no ABAP class name`);

  // the parameters both pages carry; the tab page also app
  const shared = new URLSearchParams();
  if (opts.endpoint)
    shared.set("endpoint", absolutePath(opts.endpoint, "--endpoint"));
  if (opts.logon) {
    const logon = absolutePath(opts.logon, "--logon");
    if (!logon.endsWith(".html"))
      throw new Error(`--logon '${logon}' is no page (.html)`);
    shared.set("logon", logon);
  }
  if (opts.client) {
    if (!/^\d{3}$/.test(opts.client))
      throw new Error(`--client '${opts.client}' is no client`);
    shared.set("sap-client", opts.client);
  }
  if (opts.language) {
    if (!/^[A-Za-z]{1,2}$/.test(opts.language)) {
      throw new Error(`--language '${opts.language}' is no language key`);
    }
    shared.set("sap-language", opts.language);
  }
  if (opts.themes) {
    const list = opts.themes.split(",").map((t) => t.trim());
    if (list.length !== 3 || !list.every((t) => THEME.test(t))) {
      throw new Error(
        `--themes '${opts.themes}' is not three themes <default>,<dark>,<contrast>`,
      );
    }
    shared.set("themes", list.join(","));
  }
  for (const p of opts.param || []) {
    const eq = p.indexOf("=");
    const name = eq > 0 ? p.slice(0, eq) : "";
    if (
      !/^[A-Za-z][A-Za-z0-9_]*$/.test(name) ||
      /^(app|endpoint|themes|logon|name|teams_.*)$/i.test(name)
    ) {
      throw new Error(
        `--param '${p}' is no name=value (app, endpoint, themes, logon, name and teams_* are taken)`,
      );
    }
    shared.append(name, p.slice(eq + 1));
  }
  const withApp = new URLSearchParams([["app", app], ...shared]);
  const pageUrl = new URL(path, host.origin);
  const contentUrl = `${pageUrl.href}?${withApp}`;
  const configurationUrl = `${new URL("config.html", pageUrl).href}?${withApp}`;

  const domains = [host.host];
  for (const d of opts["valid-domain"] || []) {
    const domain = d.toLowerCase();
    if (!DOMAIN.test(domain)) {
      throw new Error(
        `--valid-domain '${d}' is no domain (host name, *.domain, no scheme)`,
      );
    }
    if (!domains.includes(domain)) domains.push(domain);
  }

  const id = opts.id || stableId(`${host.origin}${path}?app=${app}`);
  if (!GUID.test(id)) throw new Error(`--id '${id}' is no GUID`);
  const version = opts.version || DEFAULTS.version;
  if (!SEMVER.test(version))
    throw new Error(`--version '${version}' is not x.y.z`);
  const accent = opts["accent-color"] || DEFAULTS.accentColor;
  if (!/^#[0-9A-Fa-f]{6}$/.test(accent))
    throw new Error(`--accent-color '${accent}' is not #RRGGBB`);

  let webApplicationInfo;
  if (opts["entra-app-id"]) {
    const entra = opts["entra-app-id"];
    if (!GUID.test(entra))
      throw new Error(`--entra-app-id '${entra}' is no GUID`);
    const resource = opts["entra-resource"] || `api://${host.host}/${entra}`;
    if (!/^api:\/\/[^\s]+$/.test(resource)) {
      throw new Error(`--entra-resource '${resource}' is no api:// URI`);
    }
    webApplicationInfo = { id: entra, resource };
  } else if (opts["entra-resource"]) {
    throw new Error("--entra-resource needs --entra-app-id");
  }

  const text = (key, option) =>
    limit(opts[option] || DEFAULTS[key], LIMITS[key], `--${option}`);

  const manifest = {
    $schema: SCHEMA_URL,
    manifestVersion: MANIFEST_VERSION,
    version,
    id,
    developer: {
      name: text("developer", "developer"),
      websiteUrl: httpsUrl(
        opts["website-url"] || DEFAULTS.websiteUrl,
        "--website-url",
      ),
      privacyUrl: httpsUrl(
        opts["privacy-url"] || DEFAULTS.privacyUrl,
        "--privacy-url",
      ),
      termsOfUseUrl: httpsUrl(
        opts["terms-url"] || DEFAULTS.termsUrl,
        "--terms-url",
      ),
    },
    name: {
      short: text("name", "name"),
      full: text("fullName", "full-name"),
    },
    description: {
      short: text("description", "description"),
      full: text("fullDescription", "full-description"),
    },
    icons: { color: ICONS.color.file, outline: ICONS.outline.file },
    accentColor: accent.toUpperCase(),
    configurableTabs: [
      {
        configurationUrl,
        canUpdateConfiguration: true,
        scopes: ["team", "groupChat"],
        context: ["channelTab", "privateChatTab", "meetingChatTab"],
      },
    ],
    staticTabs: [
      {
        entityId: PERSONAL_TAB_ID,
        name: text("tabName", "tab-name"),
        contentUrl,
        websiteUrl: contentUrl,
        scopes: ["personal"],
      },
    ],
    validDomains: domains,
    ...(webApplicationInfo ? { webApplicationInfo } : {}),
    showLoadingIndicator: false,
  };

  const icons = {
    [ICONS.color.file]: opts["color-icon"]
      ? readIcon(opts["color-icon"], ICONS.color.size, "--color-icon")
      : colorIcon(accent),
    [ICONS.outline.file]: opts["outline-icon"]
      ? readIcon(opts["outline-icon"], ICONS.outline.size, "--outline-icon")
      : outlineIcon(),
  };
  const json = `${JSON.stringify(manifest, null, 2)}\n`;
  return {
    manifest,
    json,
    icons,
    values: { id, contentUrl, configurationUrl },
  };
}

// the app package: the zip Teams takes, manifest.json first
export function buildPackage(built) {
  return zip([
    { name: "manifest.json", data: Buffer.from(built.json, "utf8") },
    ...Object.entries(built.icons).map(([name, data]) => ({ name, data })),
  ]);
}

function main() {
  try {
    const opts = parseArgs(process.argv.slice(2));
    const built = buildManifest(opts);
    const out = opts.out || DEFAULTS.out;
    if (out === "-") {
      process.stdout.write(built.json);
      return;
    }
    const dir = resolve(out);
    mkdirSync(dir, { recursive: true });
    writeFileSync(resolve(dir, "manifest.json"), built.json);
    for (const [name, data] of Object.entries(built.icons))
      writeFileSync(resolve(dir, name), data);
    const zipFile = `${dir.replace(/[\\/]+$/, "")}.zip`;
    mkdirSync(dirname(zipFile), { recursive: true });
    writeFileSync(zipFile, buildPackage(built));
    console.error(
      `manifest: ${out}/ and ${out.replace(/[\\/]+$/, "")}.zip - ` +
        `tab ${built.values.contentUrl}, id ${built.values.id}`,
    );
  } catch (e) {
    console.error(`manifest: ${e.message}`);
    process.exit(1);
  }
}

if (
  process.argv[1] &&
  resolve(process.argv[1]) === fileURLToPath(import.meta.url)
) {
  main();
}
