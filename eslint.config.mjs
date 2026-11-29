import js from "@eslint/js";
import globals from "globals";

const rules = {
  ...js.configs.recommended.rules,
  "no-unused-vars": [
    "error",
    { caughtErrors: "none", argsIgnorePattern: "^_" },
  ],
  eqeqeq: ["error", "smart"],
  "prefer-const": "error",
};

export default [
  {
    ignores: [
      "**/node_modules/**",
      // the generated BSP (scripts/build-bsp.mjs)
      "src/**",
      "dist/**",
      "test/e2e/.build/**",
      "test/e2e/.deps/**",
      "test-results/**",
      "playwright-report/**",
      // abaplint's dependency clones, the 7.02 scratch copy, a written app
      // package (npm run manifest)
      ".abaplint-deps/**",
      "build/**",
      "appPackage/**",
      // the namespace rename: the same file in every addon (its header says
      // so), linted where it comes from - and what a run leaves behind
      ".github/scripts/rename.mjs",
      ".github/abaplint/rename-deps/**",
      ".github/abaplint/output/**",
      ".github/out/**",
    ],
  },
  // the host page: browser scripts and one UI5 module, on the UI5 1.71 floor
  {
    files: ["webapp/**/*.js", "test/e2e/teams-stub.js"],
    languageOptions: {
      ecmaVersion: 2020,
      sourceType: "script",
      globals: { ...globals.browser, sap: "readonly" },
    },
    rules,
  },
  // tooling and tests
  {
    files: ["**/*.mjs"],
    languageOptions: {
      ecmaVersion: 2022,
      sourceType: "module",
      globals: { ...globals.node, ...globals.browser },
    },
    rules,
  },
];
