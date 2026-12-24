# Teams web client internals, as reachable from the page world (TFL-R1)

Research notes. Nothing in this folder builds on them yet. Every statement is
tagged **measured** (a DevTools probe ran in a signed-in page), **inferred**
(read in the client's minified bundle, not run) or **unknown**.

The internals are minified and change with every Teams build. Look things up
by the stable names below (service keys, method names, string enum values),
never by minified identifiers.

## Build read

| What | Value |
| --- | --- |
| App shell | `https://teams.cloud.microsoft/v2/`, fetched 2026-12-24 (signed out) |
| Bundle holding everything below | `hashed-assets/async-entry-a70defd02166a95e.js` (10.5 MB) |
| Client version string | unknown; probe 1 prints it |

The bundles are fetched into a scratch directory and are never committed.

## 1. Navigation by id

### Inferred: how a navigation command is built and dispatched

`coreServices.entityCommanding` is built by one factory that hands the same
`commandHandler` to some fifty per-entity services (`chat`, `channel`,
`deepLink`, `search`, `shell`, …). Each service method only assembles a plain
object and passes it on:

```text
{ entity: { type, action, id, linkedEntity }, entityOptions, command, scenarioEventData }
```

`chat.chatById(id, options, _, onEntity)` produces
`entity = { type: "chats", action: "view", id }` and
`command = options?.entityCommand`. With `options.replyChainId` it may switch
to type `chatthread` and suffix the id with `;replyChainId=…`;
`options.entityOptions.messageId` travels in `entityOptions`.

The handler (logger name `internalCommandHandler`) then:

1. fills a missing `command` with
   `{ stateTransition: "none", visibilityState: "show", correlation: { source: "Unknown" } }`
   and gives the correlation an id;
2. returns `undefined` early if the Apollo client has no context, or (behind a
   setting) if the correlation id was already seen;
3. initialises the app that owns the entity type and runs its
   `onBeforeCommandHandled` hook, which may swallow the command (resolves
   `undefined`);
4. runs the local GraphQL mutation `executeEntityCommand(entity, command,
   entityOptions, executionContext, windowId, …) @client` and resolves its
   `id`. Failures rethrow as `Error("InternalCommandHandler caught …")`.

Enums are plain strings. `stateTransition`: `none`, `flush`, `forceFlush`,
`flow`, `forceFlow`, `new`, `extend`, `OVERLAY`. `visibilityState`: `show`,
`showWithoutFocusing`, `hide`, `toggle`.

**Every first-party call site passes `entityCommand`.** None of the sixteen
`chatById` calls in the bundle uses the one-argument form. The chat list's
own row click is:

```js
chat.chatById(id, {
  entityCommand: {
    stateTransition: "forceFlush",
    visibilityState: "show",
    correlation: { id: <uuid>, source: "ChatListItem", startTimestamp: Date.now() },
  },
  entityOptions: { focusOnLoad },
});
```

Search results land on a message with
`chatById(threadId, { replyChainId, entityCommand: { stateTransition: "flush", … }, entityOptions: { messageId } })`
and on a channel message with
`channel.channelMessagesById(channelId, { replyChainId, parentTeamId, deepLinkId, entityCommand })`.
`stateTransition: "new"` opens a pop-out window; `flush` / `forceFlush`
replace the main view.

### Hypothesis for the measured failure

Measured earlier: `chatById(<one-to-one thread id>)` resolves `undefined`,
does not navigate, and an unhandled rejection carrying a bare `Event` is
logged.

Inferred cause: without `entityCommand` the command defaults to
`stateTransition: "none"`, which the window-resolution code treats as "no
destination" (it returns early when `targetWindow` is unset and the
transition is `none`). The id shape was right; the command was inert. The
bare `Event` is unexplained by this reading (it looks like a resource
`error` event, possibly unrelated) and probe 1 captures its details.

Broken-detection: `entityCommanding.chat.chatById` missing or not a function;
the call rejecting; or the target row not becoming selected within about two
seconds. Any of the three falls back to the row click.

### Other doors (inferred)

- `entityCommanding.deepLink.executeDeepLinkFromUrl(url, _, entityCommand)`:
  what Teams' search uses for a pasted message link. Tries
  `deeplinkService.executeFromUrlAsync` first, then parses the URL into an
  entity command and sends it through the same handler. Takes the deep link
  the jump already builds, so it is the candidate for a no-reload jump if
  `chatById` with `messageId` disappoints.
- `deeplinkService.executeFromUrlAsync(url, …8 args)`: lower level, needs a
  `clientLaunchId` and an execution context. Prefer the wrapper above.
- `commandHandler` (top-level key): the raw handler. No reason to call it
  directly while `entityCommanding` exists.
- `routingServices`: not read yet.

### Probe 1 (navigates): `chatById` with the chat list's own command

Opens one other one-to-one chat from the rail. Prints shapes only; any
thread id in an error message is redacted.

```js
(async () => {
  const cs = window.teamsForLinuxReactHandler._getTeams2CoreServices();
  const re = /19:[^/|\s]+@(?:unq\.gbl\.spaces|thread\.v2|thread\.skype)/;
  const rows = [...document.querySelectorAll('[data-fui-tree-item-value]')]
    .filter((el) => el.getAttribute('aria-selected') !== 'true')
    .map((el) => ({ el, id: (el.getAttribute('data-fui-tree-item-value').match(re) || [])[0] }))
    .filter((r) => r.id);
  const row = rows.find((r) => r.id.endsWith('@unq.gbl.spaces')) || rows[0];
  const out = {
    build: cs.platformService?.buildVersion,
    bundle: document.querySelector('script[src*="async-entry"]')?.src.split('/').pop(),
    candidates: rows.length, idKind: row?.id.split('@')[1], rejections: [],
  };
  const red = (s) => String(s ?? '').replace(new RegExp(re, 'g'), '<id>').slice(0, 300);
  const onRej = (e) => out.rejections.push({
    ctor: e.reason?.constructor?.name, name: e.reason?.name, message: red(e.reason?.message),
    eventType: e.reason?.type, target: e.reason?.target?.constructor?.name,
    targetSrc: (e.reason?.target?.src || '').split('/').pop().split('?')[0],
  });
  addEventListener('unhandledrejection', onRej);
  try {
    const r = await cs.entityCommanding.chat.chatById(row.id, { entityCommand: {
      stateTransition: 'forceFlush', visibilityState: 'show',
      correlation: { id: crypto.randomUUID(), source: 'ChatListItem', startTimestamp: Date.now() },
    } });
    out.resolved = typeof r;
  } catch (err) { out.threw = { name: err?.name, message: red(err?.message) }; }
  await new Promise((done) => setTimeout(done, 2000));
  removeEventListener('unhandledrejection', onRej);
  out.targetSelected = row.el.isConnected
    ? row.el.getAttribute('aria-selected') === 'true'
    : 'row re-rendered';
  console.log(JSON.stringify(out, null, 1));
})();
```

Reading the answer:

| Result | Meaning |
| --- | --- |
| `targetSelected: true` | Hypothesis confirmed. Navigation by id works with the rail's id; the proposal below stands, and probe 2 tests `messageId`. |
| `threw` with an `InternalCommandHandler caught …` message | The mutation ran and a resolver refused; the message names what is missing. |
| `targetSelected: false`, `rejections` holds an `Event` with a `targetSrc` | A lazy chunk or worker failed to load in this shell: a packaging problem, not a command-shape problem. |
| `targetSelected: false`, nothing else | The command is still swallowed; next door is `deepLink.executeDeepLinkFromUrl`. |

Result: not run yet.

### Proposal (not implemented, for decision)

Conditional on probe 1. In the extension's `quick-switcher.js`, then synced:

- `_activate(row)`: for a row of kind chat with an id matching `19:…@…`, call
  `chatById(row.id, { entityCommand })` as above; on a missing service, a
  throw, or the row not selected after the bounded wait already used there,
  click the row as today.
- `_activateHidden(row)`: same call first. It needs no rendered row, so the
  expand-section-and-click path becomes the fallback instead of the route.
- Jump: `chatById(threadId, { replyChainId, entityCommand: { stateTransition:
  "flush", … }, entityOptions: { messageId } })`, falling back to the
  reloading `location.href` deep link. Depends on probe 2.
- Channels stay on the row click until the parent team id is captured.

The service tree is reached through the shell's `reactHandler`; the extension
build has no such handle, so the call sits behind a feature test and the
extension keeps its current behaviour.

## 2. Conversation list and last-message dates

Measured (earlier probes): the page-side Apollo cache is empty and the Relay
store holds only the root; the data lives in the client data layer worker.

Unknown: which operation the rail issues, and whether `client` can issue it
for us. Not read yet.

## 3. Live signal for a new message

Unknown. Candidates by name: `notificationsHandler`, `eventing`,
`eventHandler`, `pubsub` (handed to the data client). Not read yet.

## 4. Shortcuts

Inferred, one data point: the new-chat shortcut handler calls
`chatById("newchat", { entityCommand: { …, correlation: { source:
"KeyboardShortcut" } } })`. `shortcutRegistryService` itself is not read yet.
