"use strict";

const TE_CONFIG = Object.freeze({
  BACKEND_URL: 'http://localhost:6100',
  POLL_INTERVAL_MS: 5000,
  // Safety net behind the SSE-driven refresh (the backend now publishes an
  // event on every write, relayed by the service worker as
  // SAVED_COUNTS_CHANGED), so this can stay slow.
  SAVED_POLL_INTERVAL_MS: 60000,
  // Trailing debounce for MutationObserver callbacks. Teams mutates its DOM
  // constantly (typing indicators, presence, virtualised scrolling), so every
  // observer must coalesce before doing any querySelector work.
  OBSERVER_DEBOUNCE_MS: 250,
  // Quick switcher (roadmap phase 2). A LIST of combinations, every one of
  // which opens the overlay — Ctrl+K is the gesture people reach for, and
  // Ctrl+Shift+K stays as the combination that works everywhere, including
  // inside the composer where Ctrl+K belongs to Teams (see the text-entry
  // guard in content/quick-switcher.js). Overridable from the Settings view
  // (te_quickswitch_hotkey); an empty list disables the shortcut entirely. A
  // single string is still accepted, so a value stored before this list
  // existed keeps working.
  QUICK_SWITCH_HOTKEY: Object.freeze(['Ctrl+K', 'Ctrl+Shift+K']),
  // Sidebar toggle (task 029). A page hotkey, not a chrome.commands entry: a
  // command fires on every tab, Chrome serves it before the page (so no
  // contextual guard is possible and Teams never sees the key), and its
  // suggested_key is dropped silently on a collision, repairable only from
  // chrome://extensions/shortcuts. Overridable from the Settings view
  // (te_sidebar_hotkey); an empty list disables it. Ctrl+E is TEAMS' OWN "go
  // to search" — taking it is a deliberate trade the operator chose, and the
  // mitigation is that changing it is one setting away. See
  // docs/tasks/029-sidebar-page-hotkey.md.
  SIDEBAR_HOTKEY: Object.freeze(['Ctrl+E']),
  // After asking the service worker to focus an already-open panel window
  // (content/sidebar-open.js), how long to wait before deciding the window
  // manager ignored the request. On Linux a raise is a request, not a command:
  // it can be refused, or satisfied on another workspace, and then the gesture
  // looks like nothing happened. The test is whether THIS page still has
  // focus. 250 ms leaves room for a loaded machine without letting the
  // explanation arrive after the user has pressed again (task 030).
  SIDEBAR_FOCUS_CHECK_MS: 250,
  // The activity ledger is pushed whole rather than as a delta, so it is worth
  // coalescing; and capped, so a long-lived profile cannot grow it forever.
  ACTIVITY_SYNC_DEBOUNCE_MS: 2000,
  ACTIVITY_MAX_ENTRIES: 300,
  // Teams hydrates its rail progressively at startup: rows land, get their
  // labels, then get re-sorted into their folders. Every one of those steps
  // looks exactly like traffic to the movement and unread signals, which is
  // how a two-day-old conversation ends up stamped "now". For this long after
  // the rail is first seen, snapshots are still taken but those two signals
  // record nothing. Opening a conversation stays trusted throughout: it is a
  // deliberate act, not a rendering artefact.
  ACTIVITY_SETTLE_MS: 15000,
  // Quick switcher, task 031: how long to wait for Teams to render a collapsed
  // section's rows after its header has been clicked. Rows land on the next
  // frame or two on a healthy client; the bound exists so a section Teams
  // renders empty (or a conversation it no longer has) cannot leave the
  // switcher waiting forever. Past it, the switcher rebuilds its list with
  // whatever did land and says so once.
  SECTION_EXPAND_TIMEOUT_MS: 1500,
  LOG_PREFIX: '[TE]',
  // Collect-first metrics (roadmap phase 1). Counters only — see
  // content/metrics.js and docs/metrics.md for what is deliberately NOT
  // captured.
  METRICS: Object.freeze({
    SCHEMA_VERSION: 1,
    ENABLED_KEY: 'te_metrics_enabled',
    // A POST per keystroke would be absurd; events accumulate and leave in
    // batches, whichever of these comes first.
    BATCH_MAX: 25,
    FLUSH_INTERVAL_MS: 30000,
    // A composing burst is summarised into ONE compose.typing event, flushed
    // when the user stops for this long (or sends, or leaves).
    COMPOSE_IDLE_MS: 15000,
    // How often the DOM is re-read for new messages, conversation switches and
    // call state. Same cadence as the extractor.
    POLL_INTERVAL_MS: 5000,
    // A focused span longer than this is checkpointed, so a day-long window
    // still produces usable activity data before it is ever closed.
    FOCUS_CHECKPOINT_MS: 300000,
    // A span shorter than this is noise (a click passing through the window).
    MIN_FOCUS_MS: 1000,
    // data-mid is an epoch-millisecond stamp: anything older than the session
    // start minus this grace is history being scrolled into view, not a new
    // message.
    NEW_MESSAGE_GRACE_MS: 60000,
    // More than this many unseen messages appearing at once is a history load
    // or a view switch, never real traffic.
    MAX_NEW_PER_SCAN: 5,
    // Ceiling on the in-page buffer while the service worker is unreachable.
    // The durable queue lives in the service worker; this is only a bridge.
    QUEUE_MAX: 500,
  }),
  SELECTORS: Object.freeze({
    NAV_RAIL: '[data-tid="app-bar-wrapper"]',
    CHAT_LIST: '[role="tree"]',
    MESSAGE_ACTIONS: '[data-tid="message-actions-menu-hidden-button"]',
    MESSAGE_CONTAINER: '[data-tid="chat-pane-item"]',
    MESSAGE_BODY: '[data-tid="chat-pane-message"]',
    MESSAGE_AUTHOR: '[data-tid="message-author-name"]',
    CHAT_TITLE: '[data-tid="chat-title"]',
    CHANNEL_VIEWPORT: '[data-tid="channel-pane-viewport"]',
    CHANNEL_MESSAGE: '[data-tid="channel-pane-message"]',
    CHANNEL_TITLE: '[data-tid="channelTitle-text"]',
    // UNVERIFIED against a real Teams: both were added after the last live
    // selector-health run, so neither has a verdict yet (see docs/metrics.md
    // — adding them to scripts/selector-health.js is the fix). They are in
    // TE_SELECTORS on purpose: they are the two metrics hooks most likely to
    // be wrong, and being here makes them repairable from the Inspector tab
    // instead of needing a code change.
    //
    // COMPOSER_INPUT: `ckeditor` does NOT appear in the data-tid dump of
    // tests/e2e/selector-health-report.md, so the contenteditable fallback is
    // probably what actually matches. Keep both until a probe says otherwise.
    COMPOSER_INPUT: '[data-tid="ckeditor"], div[contenteditable="true"][role="textbox"]',
    CALL_STAGE: '[data-tid="calling-stage"]',

    // --- Unread markers on a rail row, in the order the detection tries them.
    //
    // History: unread used to be decided with
    // `aria-label.toLowerCase().startsWith('unread')`. Measured against the
    // live product on 2026-08-23 (tests/e2e/selector-health-report.md):
    // aria-label is EMPTY on all 35-39 rail rows, so that test matched ZERO
    // rows even while Teams was showing unread conversations in bold with a
    // blue dot. The feature was dead code, not merely English-only.
    //
    // Teams moved the accessible marker to `aria-labelledby`, which references
    // hidden text nodes BY ELEMENT ID. `~=` matches one whitespace-separated
    // token, which is exactly how aria-labelledby is built. An element id is
    // not a displayed string, so it does not change with the interface
    // language — the repair and the locale-independence asked for in
    // docs/roadmap.md are the same change.
    //
    // These live in TE_SELECTORS, not in a content script, so they can be
    // repaired from the panel's Inspector tab the next time Microsoft moves
    // them. Do not inline these literals anywhere else.
    UNREAD_CHAT: '[aria-labelledby~="chat_list_unread_text"]',
    UNREAD_CHANNEL: '[aria-labelledby~="channel-list-unread-text"]',
    // Fallback used only when neither token matches: the blue dot Teams draws
    // on an unread CHAT row (measured: chats only, never channels). Presence
    // is not enough — the container can be there and unsized — so the row
    // counts as unread only when the dot actually renders a box.
    UNREAD_DOT: '[data-testid="dot-badge-container"]',

    // --- The rail row's own last-message date (task 028).
    //
    // MEASURED on the live rail 2026-09-19, twice. With Teams' "Show
    // timestamps in the chat list" setting ON, every row — chat, channel and
    // community alike — carries an absolute, UTC, ISO date:
    //
    //   <div id="time-chat-list-item_19:…@thread.v2" class="timestamp …">
    //     <time datetime="2026-08-11T00:11:59.094Z">8/11</time>
    //   </div>
    //
    // With the setting OFF the <time> element is still rendered and is
    // COMPLETELY empty: no datetime, no text. Hence `[datetime]` in the
    // selector — it is what tells the two states apart.
    //
    // Two shapes this deliberately does NOT key on, both measured:
    //
    //   - `data-testid="simple-collab-last-message-arrival-time"` sits on
    //     CHANNEL rows only. Keying on it would silently cover a third of the
    //     rail;
    //   - the container's `id`. It encodes the conversation id, but the
    //     separator is inconsistent — `time-chat-list-item_<id>` with an
    //     UNDERSCORE, `time-channel-list-item-<id>` with a HYPHEN. Reading
    //     from inside the row avoids the trap entirely; do not "simplify" it
    //     back into an id-built selector.
    //
    // Only the `datetime` attribute is ever read. The rendered label next to
    // it ("8/11", "3:54 PM", "2 min") is relative and localised, and parsing
    // it is the original bug.
    //
    // Here rather than in the content script so it is repairable from the
    // panel's Inspector tab the next time Microsoft moves it.
    RAIL_ROW_TIMESTAMP: 'time[datetime]',

    // --- Collapsed rail sections (task 031).
    //
    // MEASURED on the live rail 2026-09-19 (the reference rail, see
    // tests/fixtures/teams-dom/reference/): every level-1 section header
    // carries `data-conversation-folder="true"` and a `data-item-type` naming
    // what it holds — `quick-views`, `custom-folder`, `chats`,
    // `teams-and-channels`, `engage-communities`. A COLLAPSED section
    // (`aria-expanded="false"`) renders its header and NOTHING else: no
    // role="group", no rows, no <time>. The conversations inside are invisible
    // to every DOM read, which is why the switcher lists the section itself
    // and, from the section map (task 024), the conversations last seen in it.
    //
    // Only the two section kinds that hold CHATS are listed: a custom folder
    // and the system "Chats" folder. The other three hold quick views, teams
    // or communities — nothing the switcher lists as a row today.
    //
    // Whether a collapsed header carries an unread marker when a message lands
    // inside it is NOT measured; nothing here keys on one.
    RAIL_SECTION_COLLAPSED:
      '[role="treeitem"][aria-level="1"][data-conversation-folder="true"][aria-expanded="false"]',
    RAIL_SECTION_WITH_CHATS: '[data-item-type="custom-folder"], [data-item-type="chats"]',
  }),
});

// Mutable runtime copy of selectors — overridden by saved values from storage
const TE_SELECTORS = { ...TE_CONFIG.SELECTORS };

/**
 * Trailing debounce shared by the content-script MutationObservers.
 * Returns the wrapped function with a `.cancel()` so modules can tear down.
 */
function TEDebounce(fn, waitMs = TE_CONFIG.OBSERVER_DEBOUNCE_MS) {
  let timer = null;
  const wrapped = (...args) => {
    if (timer) clearTimeout(timer);
    timer = setTimeout(() => {
      timer = null;
      fn(...args);
    }, waitMs);
  };
  wrapped.cancel = () => {
    if (timer) clearTimeout(timer);
    timer = null;
  };
  return wrapped;
}

module.exports = { TE_CONFIG, TE_SELECTORS, TEDebounce };
