# Teams Enhanced content layer (`te`)

The client side of Teams Enhanced, running inside teams-for-linux as one
browser tool. The shell injects it into the Teams web app like every other
entry of the module list in `app/browser/preload.js`.

## What is here

| File | Origin | Role |
| --- | --- | --- |
| `config.js` | `extension/config.js` | `TE_CONFIG`, `TE_SELECTORS`, `TEDebounce` |
| `context.js` | `extension/content/context.js` | `TEContext`, view detection and message helpers |
| `hotkeys.js` | `extension/content/hotkeys.js` | `TEHotkeys`, the one keyboard matcher |
| `quick-switcher.js` | `extension/content/quick-switcher.js` | `TEQuickSwitcher`, the `Ctrl+K` overlay |
| `index.js` | this repository | the registered tool: load order, globals, stubs |

The four copied files are the extension's scripts **verbatim**, with exactly
two added lines each: `"use strict";` at the top (the preload's strict-mode
gate, `tests/unit/preloadStrictMode.test.js`, refuses any sloppy module it can
reach, because page script could read `require` through one) and a trailing
`module.exports`. Everything between is byte-identical to the extension, so a
sync is a plain diff:

```sh
diff <(sed '1,2d' app/browser/tools/te/hotkeys.js | head -n -2) ../teams-enhanced/extension/content/hotkeys.js
```

Do not edit them here. A fix belongs in the extension first, then is copied.
ESLint treats this folder through its own override in `eslint.config.mjs`
(the extension's globals declared, the extension's style accepted); `index.js`
follows upstream's rules.

`index.js` replays the extension's manifest load order on `globalThis`, then
provides what the extension had and this shell does not:

- `TEBus`: `send()` resolves `null`, `onMessage()` registers nothing. The
  triage chips stay empty and the ledger sync is a no-op.
- `chrome.storage.local` / `chrome.storage.onChanged`: answers the defaults it
  is given, persists nothing. Defined only when the renderer exposes no
  `chrome.storage`.

The activity ledger therefore lives in memory. The rail seeds it from Teams'
own per-row dates within seconds of startup, so persistence buys nothing yet.

## Installing and updating

Built on the machine, from this checkout — no binary is fetched from this
repository. One script builds the `.deb` and installs it (launcher, icon,
pinning, like any package); run it again to update:

```sh
git clone -b te https://github.com/exosphaera/teams-for-linux.git
cd teams-for-linux
./scripts/te-install.sh
```

It pulls `te` (never rewritten, so always a fast-forward), installs the
dependencies without their lifecycle scripts, and packages with
`npmRebuild=false`: no compiler is needed. The one native module,
`cbor-extract` (an optional accelerator for the WebAuthn backend), is taken
as the prebuilt N-API binary of its npm package; recompiling it instead needs
g++ 13 or newer (measured: g++ 11 and 12 and clang 14 reject Electron 45's
headers).

The package keeps upstream's name, `teams-for-linux`: it replaces an upstream
install and keeps its profile (`~/.config/teams-for-linux/`) and sign-in. If
upstream's apt repository is configured on the machine, remove that source,
or the next `apt upgrade` replaces this build with upstream's.

To run from the checkout instead (development): `npx electron ./app`. A
source run uses the profile `~/.config/Electron/`, not the package's; add
`--user-data-dir=$HOME/.config/teams-for-linux` to share it, with the
packaged app closed.

Then, on the Teams tab: `Ctrl+K` or `Ctrl+Shift+K` opens the overlay, type to
filter, `Enter` opens the conversation, `Escape` closes. Upstream's own key
handler (`shortcuts.js`) only binds `Ctrl` with `+`, `=`, `-`, `0` and
`Alt+Arrow`; the switcher listens in capture phase on `window` and stops
propagation for its own combinations only, plus every key while the overlay
is open.

## Keeping `te` on top of upstream

`main` mirrors upstream and is never committed to. The delta on `te` is
additive: this folder, one line in `preload.js`, one override block in
`eslint.config.mjs`; and for the local calendar API and its MCP server
(`app/te/README.md`), `app/te/`, `scripts/te-mcp.js` and one line in
`app/index.js`.

Upstream is **merged** into `te`, never rebased under it: the branch is
only ever pushed forward, so a machine running it updates with a plain
`git pull`.

```sh
git remote add upstream https://github.com/IsmaelMartinez/teams-for-linux.git
git checkout te
git fetch upstream && git merge upstream/main
npm run lint && npm run test:unit
```

## Deliberately not here yet

- Persistence of the ledger (an IPC-backed `chrome.storage` stub, or a file).
- The triage chips: they need the backend's `/messages/counts`.
- Hidden rows of collapsed sections: they need `TESectionMap`, not ported.
  The switcher's `typeof TESectionMap === 'undefined'` guard makes them absent.
- The sidebar panel, the backend as a sidecar, release packaging.
- Recency from Teams' internal services instead of the rail (below).

## DevTools probe: recency from Teams' own services

Hypothesis, unmeasured: the switcher could get its recency from Teams'
internal stores rather than from reading the rail. Upstream's
`reactHandler.js` exposes those stores. In the app's DevTools console:

```js
Object.keys(window.teamsForLinuxReactHandler._getTeams2CoreServices())
```

Then, for any key whose name suggests chats or conversations, one level down:

```js
Object.keys(window.teamsForLinuxReactHandler._getTeams2CoreServices().<key>)
```

Nothing in this folder builds on that until the probe says what is there.
