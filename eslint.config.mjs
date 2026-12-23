import globals from "globals";
import pluginJs from "@eslint/js";

export default [
  // Flat config does not read .gitignore, so local build trees (Flatpak, snap)
  // that copy the app sources are listed here too.
  {
    ignores: [
      ".claude/", "dist/", "docs-site/build/", "docs-site/.docusaurus/",
      "test-results/", "playwright-report/",
      "parts/", ".flatpak-builder/", "flatpak-build/", "snap/.snapcraft/",
    ],
  },
  { files: ["**/*.js"], languageOptions: { sourceType: "commonjs" } },
  {
    files: ["tests/e2e/**/*.js", "playwright.config.js"],
    ignores: ["tests/e2e/authenticated/helpers.js"],
    languageOptions: { sourceType: "module" },
  },
  { languageOptions: { globals: { ...globals.browser, ...globals.node } } },
  pluginJs.configs.recommended,
  {
    rules: {
      "no-var": "error",
      "eqeqeq": ["error", "always", { null: "ignore" }],
      "no-unused-vars": ["error", { argsIgnorePattern: "^_" }],
    },
  },
  // app/browser/tools/te/ holds verbatim copies of Teams Enhanced's content
  // scripts (see its README.md): they read the extension's globals, which
  // te/index.js provides at run time, and keep the extension's own style.
  {
    files: ["app/browser/tools/te/*.js"],
    ignores: ["app/browser/tools/te/index.js"],
    languageOptions: {
      globals: {
        TE_CONFIG: "readonly", TE_SELECTORS: "readonly", TEDebounce: "readonly",
        TEContext: "readonly", TEHotkeys: "readonly", TEQuickSwitcher: "readonly",
        TEBus: "readonly", TESectionMap: "readonly", chrome: "readonly",
      },
    },
    rules: {
      "no-unused-vars": ["error", { argsIgnorePattern: "^_", caughtErrors: "none" }],
      "no-useless-assignment": "off",
    },
  },
  // Playwright requires a destructuring pattern for the fixtures argument,
  // so `async ({}, testInfo) =>` is the only way to reach testInfo.
  { files: ["tests/e2e/**/*.js"], rules: { "no-empty-pattern": "off" } },
];
