"use strict";

// Teams Enhanced's content layer inside teams-for-linux. The four sibling
// files are verbatim copies of the extension's scripts (see README.md); they
// expect browser-extension globals, so this file is the extension's manifest
// load order plus the two things the extension provided and this shell does
// not: a message bus and chrome.storage.
const { TE_CONFIG, TE_SELECTORS, TEDebounce } = require("./config");
globalThis.TE_CONFIG = TE_CONFIG;
globalThis.TE_SELECTORS = TE_SELECTORS;
globalThis.TEDebounce = TEDebounce;
globalThis.TEContext = require("./context");
globalThis.TEHotkeys = require("./hotkeys");
globalThis.TEQuickSwitcher = require("./quick-switcher");

// No service worker, no backend: every request answers null, so the triage
// chips stay empty and the ledger sync is a no-op. onMessage registers
// nothing, so OPEN_QUICK_SWITCHER is simply not wired.
const TEBus = {
  send: () => Promise.resolve(null),
  onMessage() {},
};

// Answers the defaults it is given and persists nothing: the ledger lives in
// memory and the rail re-seeds it from Teams' own dates at every startup.
const storageStub = {
  local: {
    get(defaults, callback) {
      callback(defaults && typeof defaults === "object" ? { ...defaults } : {});
    },
  },
  onChanged: { addListener() {} },
};

function init(_config) {
  if (!globalThis.TEBus) globalThis.TEBus = TEBus;
  if (!globalThis.chrome?.storage) {
    globalThis.chrome = Object.assign(globalThis.chrome || {}, { storage: storageStub });
  }
  globalThis.TEQuickSwitcher.init();
}

module.exports = { init };
