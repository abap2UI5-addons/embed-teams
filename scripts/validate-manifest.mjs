#!/usr/bin/env node
// Validates a written app package against the PUBLISHED manifest schema -
// the one its $schema names, fetched from developer.microsoft.com - with
// Microsoft's manifest library (@microsoft/app-manifest, ManifestUtil, the
// validator of the Teams Toolkit), and checks the icons the manifest names:
//
//   npm run manifest:validate -- appPackage
//
// An online check (CI, .github/workflows/check-teams.yaml, job manifest);
// npm test validates the generator's output offline against the copy of the
// schema in @microsoft/app-manifest. Neither is the validation of the Teams
// Developer Portal or of the Teams admin center - README, "What is tested".

import { readFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { createRequire } from "node:module";
import { ICONS, pngSize } from "./manifest.mjs";

const require = createRequire(import.meta.url);
const { ManifestUtil } = require("@microsoft/app-manifest");

async function main() {
  const dir = resolve(process.argv[2] || "appPackage");
  const manifest = JSON.parse(readFileSync(join(dir, "manifest.json"), "utf8"));
  const problems = await ManifestUtil.validateManifest(manifest);
  for (const icon of Object.values(ICONS)) {
    const file = join(dir, icon.file);
    const { width, height } = pngSize(readFileSync(file), file);
    if (width !== icon.size || height !== icon.size) {
      problems.push(`${icon.file} is ${width}x${height}, not ${icon.size}`);
    }
  }
  if (problems.length) {
    console.error(problems.join("\n"));
    console.error(`validate-manifest: ${problems.length} problem(s)`);
    process.exit(1);
  }
  console.log(
    `validate-manifest: ${dir}/manifest.json is valid against ${manifest.$schema}`,
  );
}

main().catch((e) => {
  console.error(`validate-manifest: ${e.message}`);
  process.exit(1);
});
