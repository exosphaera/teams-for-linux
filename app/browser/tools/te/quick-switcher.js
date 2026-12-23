"use strict";

/**
 * TEQuickSwitcher — the "recent conversations" overlay (roadmap phase 2).
 *
 * The problem it solves, in the user's words: Teams mobile lists conversations
 * by decreasing activity, desktop does not. On desktop the pinned folders, the
 * favourites and the dozens of standing unreads bury the answer to "who talked
 * to me last". This is a keyboard overlay that answers exactly that question:
 * one flat list, most recent first, filter as you type, arrows + Enter to open.
 *
 * ---------------------------------------------------------------------------
 * How the ordering is decided (read this before changing the sort)
 * ---------------------------------------------------------------------------
 * Teams renders the rail grouped by folder, and each folder is sorted on its
 * own. So the DOM ORDER is a set of per-folder orders, never a global one —
 * which is precisely the user's complaint. That has not changed and is still
 * the reason this module exists: document order is kept only as a tie-break,
 * for conversations nothing has ever dated.
 *
 * What HAS changed is where the dates come from.
 *
 * --- Superseded 2026-09-19 (task 028) --------------------------------------
 * Until this date the section below concluded, from the per-folder ordering,
 * that "the real order has to be OBSERVED over time", and the module was built
 * entirely on inference: a row overtaking another, a row turning unread, the
 * user opening a conversation. The first half of that reasoning holds. The
 * conclusion did not: nobody had taken the measurement.
 *
 * MEASURED on the live rail 2026-09-19: Teams DOES publish a per-conversation
 * absolute recency — just not as DOM order. With its "show timestamps in the
 * chat list" setting ON, every rendered row carries
 * `<time datetime="2026-08-11T00:11:59.094Z">8/11</time>`, ISO and UTC, on
 * chats, channels and communities alike. The overtake / turn-unread machinery
 * was a workaround for a measurement nobody had taken.
 * ---------------------------------------------------------------------------
 *
 * So, in order of authority:
 *
 *   1. THE RAIL'S OWN DATE — primary. `_readRail()` reads
 *      TE_SELECTORS.RAIL_ROW_TIMESTAMP inside each row and `_pollActivity()`
 *      feeds it to the ledger as `observed`, at startup and on every poll. It
 *      is a measurement, not an inference, and it covers the whole rail in one
 *      read instead of waiting for something to move.
 *   2. THE LAST MESSAGE'S OWN DATE when a conversation is opened — also
 *      `observed`, read from the reading pane. Unchanged from task 027.
 *   3. THE OBSERVED-MOVEMENT MACHINERY — the FALLBACK, for when the timestamp
 *      setting is off (the <time> is then rendered completely empty: no
 *      attribute, no text) or a row simply has no date. It stays exactly as
 *      task 027 left it, guards included:
 *
 *        - a conversation OVERTAKES another in the rail (Teams re-sorts a
 *          folder when a message lands in it). Ranks are compared over the
 *          intersection of two snapshots only, so rows scrolling in and out of
 *          the virtualised rail never look like movement;
 *        - a conversation TURNS UNREAD (the aria-labelledby id tokens, so this
 *          one is locale-independent);
 *        - the user OPENS a conversation — "who I talked to recently" is half
 *          the question, and it makes the switcher behave like every other MRU
 *          switcher.
 *
 * Degrading is SILENT. No date on a row records nothing from path 1 and lets
 * paths 2 and 3 carry on exactly as before; a rail that yields no date at all
 * says so once, on one [TE] line, and never again.
 *
 * Coverage, stated honestly: path 1 covers every RENDERED row. The rail is
 * virtualised, so a conversation Teams has not rendered still has no entry —
 * unchanged from before this task, and not something to work around.
 *
 * A row APPEARING in the rail is deliberately NOT a signal: Teams virtualises
 * the list, so appearance means "scrolled into view" at least as often as it
 * means "something happened". Reading its date, on the other hand, is free and
 * says nothing about when it appeared.
 *
 * ---------------------------------------------------------------------------
 * Why an entry carries WHERE its timestamp came from (task 027)
 * ---------------------------------------------------------------------------
 * The inferred signals — a row overtaking another, a row turning unread — say
 * "something happened, roughly now"; they cannot say when. So they stamp
 * Date.now(), which is an upper bound, not a measurement. Two consequences,
 * and both bite:
 *
 *   - at startup Teams hydrates the rail progressively — rows land, get their
 *     labels, get re-sorted. Movement and unread fire throughout, and a
 *     conversation whose last message is two days old is stamped "now". That
 *     is what the SETTLING WINDOW below suppresses (ACTIVITY_SETTLE_MS);
 *   - a ledger that only moves forward can never be corrected. A real date
 *     read from the DOM is OLDER than the bad Date.now() already stored, so
 *     under a plain per-key max the wrong value wins forever.
 *
 * Each entry therefore carries its provenance, `{ ts, source }`:
 *
 *   - `observed` — parsed from an absolute date in the Teams DOM;
 *   - `derived`  — inferred from movement, from an unread marker, or from an
 *                  open where no absolute date could be read.
 *
 * `observed` REPLACES `derived`, downward included: that is the correction.
 * Same-source comparisons stay a max. The one asymmetry is deliberate and
 * documented at _supersedes(): a derived signal seen LIVE, in this session,
 * may move an observed entry forward (a message really did land), while a
 * derived value arriving from STORAGE or from the backend never may — that
 * merge path is exactly where an old uncorrected number would come back and
 * re-poison an entry the user just fixed.
 *
 * The ledger is in memory during a session, persisted through the service
 * worker (single writer, see CLAUDE.md) into `te_conversation_activity`, and
 * mirrored to the Go backend, which historises it for the phase 4 metrics.
 * All three degrade independently: with none of them the switcher still opens
 * and still lists conversations, in rail order.
 *
 * ---------------------------------------------------------------------------
 * What it lists
 * ---------------------------------------------------------------------------
 * --- Superseded 2026-09-22 (task 031) --------------------------------------
 * Until this date this section read: "Only conversations currently in the
 * rail's DOM. The ledger could resurrect conversations Teams has virtualised
 * away, but the switcher opens a conversation by clicking its rail row —
 * listing a row we cannot click would be an entry that does nothing. Visible,
 * therefore openable." The reasoning holds for a row Teams has scrolled out of
 * a virtualised list. It did not account for a whole SECTION the user has
 * collapsed: Teams then renders the header and nothing else — no group, no
 * rows, no <time> — so a conversation living there was neither listed, nor
 * dated, nor openable, and a message landing in it was invisible to this
 * overlay until the section was expanded by hand.
 * ---------------------------------------------------------------------------
 *
 * Three kinds of row, from two reads that are kept apart on purpose:
 *
 *   1. RENDERED conversations and channels — `_readRail()`, exactly as before.
 *      That function keeps its contract (rendered rows only) because
 *      `_pollActivity()` builds its movement snapshots on it and
 *      `_seedFromRail()` reads its dates; a section or a hidden row in that
 *      list would pollute the overtake comparison.
 *   2. COLLAPSED SECTIONS that hold chats — `_readHidden()`, one row of
 *      `kind: 'section'` per collapsed custom folder or "Chats" folder
 *      (TE_SELECTORS.RAIL_SECTION_COLLAPSED / RAIL_SECTION_WITH_CHATS,
 *      measured 2026-09-19). Rendered as not-a-conversation: a leading ▸, no
 *      unread dot, no chips, no "when". Enter EXPANDS it in place and keeps
 *      the overlay open: the header is clicked, the rows are awaited (bounded,
 *      TE_CONFIG.SECTION_EXPAND_TIMEOUT_MS), and the list is rebuilt with the
 *      filter text preserved. The rows that just landed carry their own
 *      `<time datetime>` and are seeded `observed` like any other, so they
 *      sort on their real dates — one extra Enter and true dates, instead of a
 *      guess.
 *   3. HIDDEN conversations — also `_readHidden()`: for each such section,
 *      every entry of the section map (TESectionMap, task 024) filed under
 *      that folder and not rendered in the rail becomes a `kind: 'chat'` row
 *      with `el: null` and `hidden: true`, rendered dimmed with "in <section>
 *      · collapsed". Its sort key is the ledger's last-known timestamp, like
 *      every row, so a stale entry sinks and its "when" says how stale. Enter
 *      goes through `_activateHidden()`, the ONE place that knows how such a
 *      row is opened today (expand the section, await the row, click it as
 *      `_activate()` does), so a measured deep-link route can replace it later
 *      without touching the listing.
 *
 * Nothing in this task records a date it did not read from the DOM: a section
 * row and a hidden row are undated until Teams renders them. Whether a
 * collapsed header carries an unread marker when a message lands inside is
 * NOT measured, and nothing here keys on one — see
 * docs/tasks/031-switcher-collapsed-sections.md, part D.
 */

const TEQuickSwitcher = {
  /** Shown for group chats nobody named — Teams renders those with no label. */
  UNNAMED_LABEL: 'Untitled conversation',
  /** Shown for a collapsed section whose header yields no title (task 031). */
  UNNAMED_SECTION_LABEL: 'Untitled section',

  _injected: false,
  _host: null,
  /**
   * The closed shadow root. Closed so Teams' CSS and scripts cannot reach in
   * (same reasoning as fab.js); kept on the singleton because that makes it
   * reachable from the DOM specs, which is the only way to assert on what the
   * overlay actually rendered.
   */
  _shadow: null,
  _input: null,
  _list: null,
  _empty: null,

  _open: false,
  /** Parsed combinations, any of which opens the overlay. */
  _hotkeys: [],
  /** Raw configured value (string or list); null until storage has answered. */
  _hotkeyValue: null,
  _items: [],
  _filtered: [],
  /** Folded query tokens of the current filter — reused to bold the matches. */
  _tokens: [],
  _selected: 0,
  _restoreFocusTo: null,
  /** The `n / total` element in the input row. */
  _count: null,

  /**
   * Last answer of GET /messages/counts, or null before the first one — the
   * data behind the state chips (design review D3/D4). Refreshed once per
   * open; the sequence number discards an answer a newer open has overtaken.
   */
  _counts: null,
  _countsFetchSeq: 0,

  /** conversation id -> { ts: epoch ms, source: 'observed' | 'derived' }. */
  _activity: new Map(),
  /** Previous rail snapshot, for the overtake / unread comparison. */
  _snapshot: null,
  /** Has any rail row ever yielded a date? Gates the one dateless [TE] line. */
  _railDatesSeen: false,
  /** Has that line already been printed? It is said once per session. */
  _railDatelessLogged: false,
  /**
   * While Date.now() is below this, the rail is still hydrating and the
   * movement / unread signals record nothing. 0 until the rail is first seen;
   * the DOM specs set it back to 0 to test the settled behaviour.
   */
  _settleUntil: 0,
  _lastViewed: '',
  _syncTimer: null,

  _railObserver: null,
  _observedRail: null,
  _pollDebounced: null,
  _railRetryTimer: null,
  _keyHandler: null,
  /**
   * The bounded wait for a collapsed section's rows (task 031): `{ observer,
   * timer }` while one is in flight, null otherwise. One at a time — a second
   * Enter on the same header before its rows land would click it again, and a
   * click toggles.
   */
  _expandWait: null,

  init() {
    if (this._injected) return;
    this._injected = true;

    this._build();
    this._loadHotkey();
    this._loadActivity();

    this._keyHandler = (event) => this._onKeyDown(event);
    // Capture on window: the earliest point in the dispatch, so Teams' own
    // document-level shortcuts never see a key the overlay is using.
    window.addEventListener('keydown', this._keyHandler, true);

    TEBus.onMessage('OPEN_QUICK_SWITCHER', () => {
      this.open();
      return { ok: true };
    });

    this._pollDebounced = TEDebounce(() => this._pollActivity());
    this._watchRail();

    console.log(TE_CONFIG.LOG_PREFIX, 'Quick switcher initialized');
  },

  destroy() {
    if (this._keyHandler) window.removeEventListener('keydown', this._keyHandler, true);
    this._keyHandler = null;
    if (this._railRetryTimer) clearTimeout(this._railRetryTimer);
    this._railRetryTimer = null;
    if (this._syncTimer) clearTimeout(this._syncTimer);
    this._syncTimer = null;
    this._pollDebounced?.cancel();
    this._railObserver?.disconnect();
    this._railObserver = null;
    this._observedRail = null;
    this._cancelExpandWait();
    // A rebuilt switcher watches a rail that is about to hydrate again.
    this._snapshot = null;
    this._settleUntil = 0;
    this._railDatesSeen = false;
    this._railDatelessLogged = false;
    this.close();
    this._host?.remove();
    this._host = null;
    this._shadow = null;
    // Reversible on purpose: init() after destroy() rebuilds the overlay
    // rather than silently doing nothing.
    this._injected = false;
  },

  // -------------------------------------------------------------------------
  // Hotkey
  // -------------------------------------------------------------------------

  /**
   * The combinations the switcher answers to.
   *
   * Parsing, matching and the text-entry guard all live in TEHotkeys
   * (content/hotkeys.js, task 029) — shared with the sidebar hotkey, because
   * two copies of a keyboard matcher are two copies that drift. The rules are
   * unchanged and their reasoning is recorded there: a combination with no
   * Ctrl/Alt/Meta is refused, Space normalises, an empty value disables the
   * whole set, and a Ctrl+<letter> stands down inside a text entry only while
   * that entry holds a non-collapsed selection (027 and its amendment).
   *
   * What stays here is what is the SWITCHER'S: its storage key, its default,
   * and the fact that its list is honoured live.
   */
  _parseHotkeys(value) {
    return TEHotkeys.parseList(value);
  },

  _loadHotkey() {
    const fallback = TE_CONFIG.QUICK_SWITCH_HOTKEY;
    const apply = (value) => {
      // A list or a bare string: te_quickswitch_hotkey held a single combo
      // before task 027 and an upgraded profile must not lose it.
      this._hotkeyValue = Array.isArray(value) ? value.slice() : String(value ?? '');
      this._hotkeys = this._parseHotkeys(this._hotkeyValue);
    };

    chrome.storage.local.get({ te_quickswitch_hotkey: fallback }, (result) => {
      apply(result.te_quickswitch_hotkey);
    });
    chrome.storage.onChanged.addListener((changes) => {
      if (!changes.te_quickswitch_hotkey) return;
      apply(changes.te_quickswitch_hotkey.newValue);
      console.log(TE_CONFIG.LOG_PREFIX, 'Quick switcher hotkey updated');
    });
  },

  _matchesHotkey(event) {
    return TEHotkeys.matchesAny(this._hotkeys, event);
  },

  /**
   * The single keyboard entry point.
   *
   * While the overlay is open every key is stopped here so Teams reacts to
   * none of them. stopPropagation only silences other LISTENERS — the default
   * action still runs, which is what lets the user keep typing into the search
   * box. Keys the overlay acts on additionally get preventDefault().
   */
  _onKeyDown(event) {
    if (this._matchesHotkey(event)) {
      event.preventDefault();
      event.stopImmediatePropagation();
      this.toggle();
      return;
    }

    if (!this._open) return;
    event.stopImmediatePropagation();

    switch (event.key) {
      case 'Escape':
        event.preventDefault();
        this.close();
        break;
      case 'ArrowDown':
        event.preventDefault();
        this._move(1);
        break;
      case 'ArrowUp':
        event.preventDefault();
        this._move(-1);
        break;
      case 'Home':
        event.preventDefault();
        this._select(0);
        break;
      case 'End':
        event.preventDefault();
        this._select(this._filtered.length - 1);
        break;
      case 'Enter':
        event.preventDefault();
        this._confirm();
        break;
      case 'Tab':
        // Focus must not escape the overlay into the Teams page behind it.
        event.preventDefault();
        this._move(event.shiftKey ? -1 : 1);
        break;
      default:
        break;
    }
  },

  // -------------------------------------------------------------------------
  // Reading the rail
  // -------------------------------------------------------------------------

  /** Conversation id: whatever follows the LAST pipe, as everywhere else. */
  _conversationId(item) {
    const value = (item.getAttribute('data-fui-tree-item-value') || '').trim();
    if (!value) return '';
    const pipe = value.lastIndexOf('|');
    return (pipe >= 0 ? value.substring(pipe + 1) : value).trim();
  },

  /** First non-empty span of the row's label area, like saved-badges.js. */
  _nameOf(item) {
    const main = item.querySelector('.fui-TreeItemLayout__main');
    if (!main) return '';
    for (const span of main.querySelectorAll('span')) {
      const text = span.textContent.trim();
      if (text) return text;
    }
    return '';
  },

  /**
   * Every conversation and channel currently rendered in the rail, in document
   * order.
   *
   * Two rows are skipped. First, containers: a TEAM is a level-2 treeitem just
   * like a conversation and the two are otherwise indistinguishable, so they
   * are told apart by expandability — a team holds a role="group" of channels,
   * and carries aria-expanded whether or not that group is currently rendered.
   * A conversation is never expandable. Second, rows with neither a name nor an
   * id, which nothing could label or open.
   *
   * Duplicates are collapsed on the id: Teams happily shows one conversation in
   * two folders, and a switcher that offers the same chat twice is noise.
   */
  _readRail() {
    const rail = document.querySelector(TE_SELECTORS.CHAT_LIST);
    if (!rail) return [];

    const rows = [];
    const seen = new Set();

    rail
      .querySelectorAll('[role="treeitem"][aria-level="2"], [role="treeitem"][aria-level="3"]')
      .forEach((item) => {
        const level = item.getAttribute('aria-level');
        const expandable =
          item.hasAttribute('aria-expanded') || !!item.querySelector('[role="group"]');
        if (level === '2' && expandable) return;

        const id = this._conversationId(item);
        const name = this._nameOf(item);
        if (!id && !name) return;
        if (id && seen.has(id)) return;
        if (id) seen.add(id);

        rows.push({
          id,
          name,
          label: name || this.UNNAMED_LABEL,
          kind: level === '3' ? 'channel' : 'chat',
          parent: level === '3' ? this._teamNameOf(item) : '',
          unread: TEContext.isRailRowUnread(item),
          // Task 028: the row's own last-message date, 0 when it has none.
          at: this._rowTimestamp(item),
          el: item,
        });
      });

    return rows;
  },

  /**
   * Epoch ms of a rail row's last message, or 0 (task 028).
   *
   * MEASURED on the live rail 2026-09-19: with Teams' chat-list timestamp
   * setting on, every row carries an absolute UTC date next to its localised
   * short label, and `[datetime]` in TE_SELECTORS.RAIL_ROW_TIMESTAMP is what
   * tells that state from the setting being off (the <time> is then rendered
   * completely empty).
   *
   * The lookup is done FROM INSIDE THE ROW, on purpose. The obvious-looking
   * alternatives are both traps, and both are measured:
   *
   *   - the container `id` encodes the conversation id, but with an
   *     inconsistent separator — `time-chat-list-item_<id>` with an underscore
   *     against `time-channel-list-item-<id>` with a hyphen. Building the
   *     selector from the id would work on one kind of row and silently miss
   *     the other. Do not "simplify" this back;
   *   - `data-testid="simple-collab-last-message-arrival-time"` sits on
   *     CHANNEL rows only, so keying on it would cover a third of the rail and
   *     look like it worked.
   *
   * Only the attribute is read, never the rendered label ("8/11", "3:54 PM",
   * "2 min"): that one is relative and localised, and parsing it is the
   * original bug. `datetime` is named by the HTML <time> element itself, not
   * by Teams, which is why it is not a selector of its own.
   *
   * A team row never reaches here — _readRail() skips it — so this can never
   * read a nested channel's date and attribute it to its team.
   */
  _rowTimestamp(item) {
    const node = item.querySelector(TE_SELECTORS.RAIL_ROW_TIMESTAMP);
    if (!node) return 0;
    return this._parseAbsolute(node.getAttribute('datetime'));
  },

  /** The team a channel row belongs to — the same closest() walk as the badges. */
  _teamNameOf(item) {
    const team = item.closest('[role="group"]')?.closest('[role="treeitem"][aria-level="2"]');
    return team ? this._nameOf(team) : '';
  },

  /**
   * What the rail does NOT render (task 031): every collapsed section that
   * holds chats, followed by the conversations the section map last saw in
   * it and that no rendered row already lists.
   *
   * MEASURED 2026-09-19: a collapsed section is its header and nothing else.
   * So the section itself becomes a row (`kind: 'section'`, the header as
   * `el`, the folder id so it can be found again), and its known members
   * become `kind: 'chat'` rows with `el: null` and `hidden: true` — undated
   * here (`at: 0`, nothing was read from the DOM), sorted on whatever the
   * ledger remembers, exactly like every other row.
   *
   * Section identity and title are the section map's (`identity()`): the two
   * modules must agree on the folder key, and the map's entries carry that
   * same key, so the lookup is a plain equality. Only the section kinds that
   * hold chats are listed (TE_SELECTORS.RAIL_SECTION_WITH_CHATS); a collapsed
   * "Teams and channels", quick-views or communities section is skipped, as
   * are its map entries.
   *
   * `rendered` is `_readRail()`'s answer, passed in rather than re-read so the
   * two reads are of the same instant. This function is deliberately NOT part
   * of `_readRail()`: see the module header.
   */
  _readHidden(rendered) {
    if (typeof TESectionMap === 'undefined') return [];
    const rail = document.querySelector(TE_SELECTORS.CHAT_LIST);
    if (!rail) return [];

    const listed = new Set(rendered.map((row) => row.id).filter(Boolean));
    const map = TESectionMap.map();
    const entries = map && typeof map === 'object' ? Object.entries(map) : [];
    const rows = [];

    rail.querySelectorAll(TE_SELECTORS.RAIL_SECTION_COLLAPSED).forEach((section) => {
      if (!section.matches(TE_SELECTORS.RAIL_SECTION_WITH_CHATS)) return;
      const { folder, title } = TESectionMap.identity(section);
      if (!folder) return;

      const label = title || this.UNNAMED_SECTION_LABEL;
      rows.push({
        id: '',
        name: title,
        label,
        kind: 'section',
        parent: '',
        unread: false,
        at: 0,
        el: section,
        folder,
        hidden: false,
      });

      for (const [id, entry] of entries) {
        if (!id || !entry || entry.folder !== folder) continue;
        if (listed.has(id)) continue;
        listed.add(id);
        const name = typeof entry.name === 'string' ? entry.name : '';
        rows.push({
          id,
          name,
          label: name || this.UNNAMED_LABEL,
          kind: 'chat',
          parent: label,
          unread: false,
          at: 0,
          el: null,
          folder,
          hidden: true,
        });
      }
    });

    return rows;
  },

  /**
   * The collapsed section header whose folder id is the row's, looked up
   * fresh — the rail may have re-rendered since the overlay opened — with the
   * element the row was built from as the fallback. A section that is no
   * longer collapsed is only reachable through that fallback, and
   * `_expandSection()` then has nothing to click.
   */
  _resolveSection(row) {
    if (typeof TESectionMap !== 'undefined' && row.folder) {
      const rail = document.querySelector(TE_SELECTORS.CHAT_LIST);
      const sections = rail ? rail.querySelectorAll(TE_SELECTORS.RAIL_SECTION_COLLAPSED) : [];
      for (const section of sections) {
        if (TESectionMap.identity(section).folder === row.folder) return section;
      }
    }
    return row.el?.isConnected ? row.el : null;
  },

  // -------------------------------------------------------------------------
  // Activity ledger
  // -------------------------------------------------------------------------

  _loadActivity() {
    chrome.storage.local.get({ te_conversation_activity: {} }, (result) => {
      this._mergeActivity(result.te_conversation_activity);

      // The backend copy outlives a wiped browser profile and is what phase 4
      // will report on. Absent backend, absent service worker: nothing breaks.
      //
      // Everything it answers is taken as `derived`, whatever its own quality:
      // POST /activity is forward-only and carries no provenance, so the
      // backend still holds the pre-027 Date.now() stamps and cannot be told
      // about a correction. Reading it as derived is what stops it from
      // re-poisoning, at every single startup, an entry the user has fixed
      // locally. Giving /activity a provenance column is a separate decision.
      TEBus.send('API_CALL', { method: 'GET', path: '/activity' }).then((entries) => {
        if (!Array.isArray(entries)) return;
        const map = {};
        entries.forEach((entry) => {
          if (entry && entry.conversationId) map[entry.conversationId] = entry.lastActivityAt;
        });
        this._mergeActivity(map);
      });
    });
  },

  /**
   * An entry in the shape the ledger keeps, or null.
   *
   * A bare number is what every profile stored before task 027; it is read as
   * `derived`, which is exactly what it was. Nobody's ledger is dropped on
   * upgrade.
   */
  _normalizeEntry(value) {
    const raw = value && typeof value === 'object' ? value : { ts: value, source: 'derived' };
    const ts = Number(raw.ts);
    if (!Number.isFinite(ts) || ts <= 0) return null;
    return { ts, source: raw.source === 'observed' ? 'observed' : 'derived' };
  },

  /**
   * Does `next` replace `current`?
   *
   *   - nothing stored           -> yes;
   *   - observed over derived    -> yes, DOWNWARD INCLUDED. A real date read
   *                                 from the DOM is older than the Date.now()
   *                                 an inference stamped, so without this the
   *                                 wrong value would win forever;
   *   - same provenance          -> forward only, as before;
   *   - derived over observed    -> only when the signal was seen LIVE and is
   *                                 strictly newer. A message really did land
   *                                 in that conversation just now, and
   *                                 refusing it would freeze the ordering of
   *                                 every conversation already read. The same
   *                                 value arriving from storage or from the
   *                                 backend (`live` false) is refused: that
   *                                 path carries old, uncorrected numbers and
   *                                 is where re-poisoning comes from.
   */
  _supersedes(current, next, live) {
    if (!current) return true;
    if (next.source === current.source) return next.ts > current.ts;
    if (next.source === 'observed') return true;
    return !!live && next.ts > current.ts;
  },

  /** Merge a stored or remote ledger. Never a live signal — see _supersedes. */
  _mergeActivity(map, source) {
    if (!map || typeof map !== 'object') return;
    for (const [id, value] of Object.entries(map)) {
      if (!id) continue;
      const entry = this._normalizeEntry(value);
      if (!entry) continue;
      if (source) entry.source = source === 'observed' ? 'observed' : 'derived';
      if (this._supersedes(this._activity.get(id), entry, false)) this._activity.set(id, entry);
    }
  },

  /** Record a signal seen in this session. `source` defaults to `derived`. */
  _record(id, timestamp, source) {
    if (!id) return false;
    const entry = this._normalizeEntry({ ts: timestamp, source: source || 'derived' });
    if (!entry) return false;
    if (!this._supersedes(this._activity.get(id), entry, true)) return false;
    this._activity.set(id, entry);
    this._scheduleSync();
    return true;
  },

  /** The ledger's timestamp for a conversation — what the sort reads. */
  _timestampOf(id) {
    return this._activity.get(id)?.ts || 0;
  },

  /**
   * Persist the WHOLE ledger rather than a delta: it is a few dozen numbers,
   * and a dropped message then costs nothing — the next sync carries the same
   * state again. The service worker owns the merge and the backend push.
   */
  _scheduleSync() {
    if (this._syncTimer) return;
    this._syncTimer = setTimeout(() => {
      this._syncTimer = null;
      TEBus.send('RECORD_ACTIVITY', { activity: this._activitySnapshot() });
    }, TE_CONFIG.ACTIVITY_SYNC_DEBOUNCE_MS);
  },

  /**
   * The ledger as a plain object, newest entries first, capped. Provenance
   * travels with every entry: the service worker owns the stored copy and
   * applies the same rules, so a correction that won here is not silently
   * reverted on its way to storage.
   */
  _activitySnapshot() {
    const entries = [...this._activity.entries()]
      .sort((a, b) => b[1].ts - a[1].ts)
      .slice(0, TE_CONFIG.ACTIVITY_MAX_ENTRIES);
    const out = {};
    for (const [id, entry] of entries) out[id] = { ts: entry.ts, source: entry.source };
    return out;
  },

  _watchRail() {
    this._railRetryTimer = null;
    const rail = document.querySelector(TE_SELECTORS.CHAT_LIST);
    if (!rail) {
      this._railRetryTimer = setTimeout(() => this._watchRail(), 2000);
      return;
    }

    this._observedRail = rail;
    // The rail exists, and is now going to fill up. Everything the movement
    // and unread signals see until the window closes is hydration.
    if (!this._settleUntil) this._settleUntil = Date.now() + TE_CONFIG.ACTIVITY_SETTLE_MS;
    this._railObserver = new MutationObserver(this._pollDebounced);
    this._railObserver.observe(rail, {
      childList: true,
      subtree: true,
      attributes: true,
      // `datetime` is task 028's primary signal, so a row whose date changes
      // without anything else moving still wakes a poll. It is cheap: Teams
      // rewrites the attribute only when a message lands, never on the
      // "2 min" -> "3 min" label tick (that is character data, not an
      // attribute, and is not observed).
      attributeFilter: [
        'aria-label',
        'aria-labelledby',
        'data-tabster',
        'data-fui-tree-item-value',
        'datetime',
      ],
    });

    this._pollActivity();
  },

  /**
   * Compare the rail against the previous snapshot and stamp what moved.
   *
   * Ranks are computed over the INTERSECTION of the two snapshots: both lists
   * then hold the same set of ids, so a lower rank means "overtook something"
   * and nothing else. Rows that scrolled in or out of the virtualised rail
   * shift no rank, and are never mistaken for activity.
   *
   * Two guards sit in front of that comparison, both about startup:
   *
   *   - the SETTLING WINDOW. A snapshot is taken as usual, but nothing is
   *     recorded while the rail is still hydrating. Teams re-sorts a folder as
   *     its rows arrive, and every one of those re-sorts is an overtake that
   *     never happened;
   *   - the STABLE SET. Even after the window, ranks are only trusted when the
   *     two snapshots hold the same ids. The intersection protects against
   *     rows scrolling in and out; it does not protect against a set that is
   *     still filling up, where a row landing above another makes that other
   *     row look like it moved. A changed set refreshes the snapshot and waits
   *     for the next poll.
   *
   * Neither guard touches the open-a-conversation signal: that is a deliberate
   * user act, trusted from the first poll.
   */
  _pollActivity() {
    const now = Date.now();
    const rows = this._readRail().filter((row) => row.id);
    const order = rows.map((row) => row.id);
    const unread = new Map(rows.map((row) => [row.id, row.unread]));
    const previous = this._snapshot;

    const settling = now < this._settleUntil;
    const stableSet =
      !!previous &&
      order.length === previous.order.length &&
      order.every((id) => previous.unread.has(id));

    if (previous && !settling && stableSet) {
      const common = new Set(order.filter((id) => previous.unread.has(id)));
      const nowRank = new Map();
      order.filter((id) => common.has(id)).forEach((id, index) => nowRank.set(id, index));
      const wasRank = new Map();
      previous.order.filter((id) => common.has(id)).forEach((id, index) => wasRank.set(id, index));

      for (const id of common) {
        if (nowRank.get(id) < wasRank.get(id)) this._record(id, now, 'derived');
        if (unread.get(id) && !previous.unread.get(id)) this._record(id, now, 'derived');
      }
    }

    this._snapshot = { order, unread };

    this._seedFromRail(rows, settling);

    const current = TEContext.getConversationId();
    if (current && current !== this._lastViewed) {
      this._lastViewed = current;
      const seen = this._lastMessageAt();
      if (seen) this._record(current, seen, 'observed');
      else this._record(current, now, 'derived');
    }
  },

  /**
   * Seed the ledger from the rail's own dates (task 028) — the PRIMARY signal.
   *
   * Every rendered row that publishes an absolute date is recorded as
   * `observed`, at startup and on every poll. This is a measurement, so it is
   * not subject to the settling window or the stable-set rule: those two exist
   * because movement and unread markers cannot date anything, and a date read
   * off a hydrating row is as true as one read off a settled one.
   *
   * THE INTERACTION WITH `_supersedes()` THAT LOOKS LIKE A CONFLICT AND IS NOT
   * ------------------------------------------------------------------------
   * A live `derived` signal (an overtake, a turn-unread) may move an
   * `observed` entry FORWARD — that is 027's one deliberate asymmetry. The
   * next poll then re-reads this row and writes `observed` again, possibly
   * DOWNWARD, undoing it. That is self-correcting, not a fight, and it must be
   * left alone:
   *
   *   - if a message really did land, Teams has updated the row's `datetime`
   *     too, so the newer `observed` value IS the right one and nothing is
   *     undone;
   *   - if the overtake was a false positive, undoing it is precisely what
   *     should happen.
   *
   * Whoever comes to "fix" this by special-casing one of the two paths would
   * be removing the correction, not a conflict. `_supersedes()` stays as 027
   * wrote it.
   *
   * Degrading is silent: no date on a row simply records nothing here and
   * leaves 027's fallback machinery to carry on. A rail that yields no date at
   * all — the timestamp setting is off — says so ONCE, because it is a
   * user-fixable prerequisite (docs/manual-ops.md) and not an error.
   */
  _seedFromRail(rows, settling) {
    let dated = 0;
    for (const row of rows) {
      if (!row.at) continue;
      dated++;
      this._record(row.id, row.at, 'observed');
    }

    if (dated) {
      this._railDatesSeen = true;
      return;
    }
    // Not while the rail is still hydrating: rows land before their timestamps
    // do, and one line about a setting the user has actually enabled would be
    // worse than no line at all.
    if (settling || !rows.length || this._railDatesSeen || this._railDatelessLogged) return;
    this._railDatelessLogged = true;
    console.log(
      TE_CONFIG.LOG_PREFIX,
      'Quick switcher: no rail row carries a date — Teams\' chat-list timestamp ' +
        'setting looks off. Falling back to observed movement (see docs/manual-ops.md).',
    );
  },

  /**
   * Epoch ms of the last message in the conversation on screen, or 0.
   *
   * The only measurement in the whole ledger. The pane is walked from the
   * bottom because the last message is the one that dates the conversation,
   * and because a message can carry no timestamp at all (Teams groups
   * consecutive messages from one author under a single one).
   */
  _lastMessageAt() {
    // CHANNEL_MESSAGE matches a whole thread, root post plus replies, so the
    // individual posts inside it are what carries a date — the same pair of
    // selectors TEContext.getAllMidElements() reads.
    const selector =
      TEContext.getViewType() === 'channel'
        ? `${TE_SELECTORS.CHANNEL_MESSAGE} [data-mid]`
        : TE_SELECTORS.MESSAGE_CONTAINER;
    const nodes = document.querySelectorAll(selector);
    for (let i = nodes.length - 1; i >= 0; i--) {
      const at = this._parseAbsolute(TEContext.getTimestamp(nodes[i]));
      if (at) return at;
    }
    return 0;
  },

  /**
   * Epoch ms of an ISO-8601 date, or 0 for anything else.
   *
   * getTimestamp() falls back to the RENDERED label when a message carries no
   * `datetime` attribute, and that label is relative and localised — "2min",
   * "Hier", "Yesterday". Parsing it is the bug this is fixing, not the fix, so
   * the shape is checked before Date.parse is allowed anywhere near it.
   */
  _parseAbsolute(value) {
    if (typeof value !== 'string') return 0;
    const text = value.trim();
    if (!/^\d{4}-\d{2}-\d{2}[T ]/.test(text)) return 0;
    const ts = Date.parse(text);
    return Number.isFinite(ts) && ts > 0 ? ts : 0;
  },

  // -------------------------------------------------------------------------
  // Sorting and filtering
  // -------------------------------------------------------------------------

  /**
   * Fold a label down to something a hurried French speaker can type: accents
   * stripped, case ignored, typographic apostrophes turned into plain ones
   * (nobody types U+2019 in "Direction des Systèmes d'Information").
   */
  _fold(value) {
    return String(value)
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[\u2018\u2019\u201b]/g, "'")
      .toLowerCase();
  },

  /**
   * Observed recency first, rail order for everything we have never seen move.
   * The rail order tie-break is what makes the very first use of the switcher
   * useful, before the ledger has learned anything.
   */
  _sort(rows) {
    return rows
      .map((row, index) => ({ row, index }))
      .sort((a, b) => {
        const left = this._timestampOf(a.row.id);
        const right = this._timestampOf(b.row.id);
        if (left !== right) return right - left;
        return a.index - b.index;
      })
      .map((entry) => entry.row);
  },

  /**
   * Every whitespace-separated token must appear somewhere in the row's name
   * or its team, so "am rou" finds "Amélie Rousseau". Matches keep the recency
   * order — the point of the feature is the order, not a relevance score.
   */
  _applyFilter(query) {
    const tokens = this._fold(query).split(/\s+/).filter(Boolean);
    this._tokens = tokens;
    this._filtered = tokens.length
      ? this._items.filter((row) => {
          const haystack = this._fold(`${row.label} ${row.parent}`);
          return tokens.every((token) => haystack.includes(token));
        })
      : this._items.slice();
    this._selected = 0;
    this._renderList();
  },

  /**
   * Where the current tokens sit inside a label, as merged [start, end) ranges
   * over the ORIGINAL string — what _renderName wraps in <b>.
   *
   * The filter matches in folded space (_fold), where "amelie" finds "Amélie";
   * folding can change a string's length (one precomposed é decomposes into an
   * e plus a stripped accent), so a folded index is not an original index. The
   * label is therefore folded one code point at a time, remembering which
   * original span every folded unit came from, and the folded match positions
   * are mapped back through that. Code points whose fold is empty (a stray
   * combining mark) contribute no unit and simply ride along inside whatever
   * range surrounds them. Overlapping token hits are merged so the markup
   * never nests.
   */
  _matchRanges(label, tokens) {
    if (!tokens.length) return [];
    const text = String(label);

    let folded = '';
    const spanStart = [];
    const spanEnd = [];
    let offset = 0;
    for (const ch of text) {
      const piece = this._fold(ch);
      for (let i = 0; i < piece.length; i++) {
        spanStart.push(offset);
        spanEnd.push(offset + ch.length);
      }
      folded += piece;
      offset += ch.length;
    }

    const ranges = [];
    for (const token of tokens) {
      for (let at = folded.indexOf(token); at !== -1; at = folded.indexOf(token, at + 1)) {
        ranges.push([spanStart[at], spanEnd[at + token.length - 1]]);
      }
    }
    if (!ranges.length) return [];

    ranges.sort((a, b) => a[0] - b[0]);
    const merged = [ranges[0]];
    for (let i = 1; i < ranges.length; i++) {
      const [start, end] = ranges[i];
      const last = merged[merged.length - 1];
      if (start <= last[1]) last[1] = Math.max(last[1], end);
      else merged.push([start, end]);
    }
    return merged;
  },

  /**
   * Fill the name span: text nodes, with <b> around the matched ranges. Built
   * node by node like everything else in the row — the label is text from the
   * Teams DOM and must never be parsed as HTML. The span's textContent stays
   * exactly the label, so nothing reading the text ever sees the highlight.
   */
  _renderName(span, label, ranges) {
    let cursor = 0;
    for (const [start, end] of ranges) {
      if (start > cursor) span.appendChild(document.createTextNode(label.slice(cursor, start)));
      const match = document.createElement('b');
      match.textContent = label.slice(start, end);
      span.appendChild(match);
      cursor = end;
    }
    if (cursor < label.length) span.appendChild(document.createTextNode(label.slice(cursor)));
  },

  // -------------------------------------------------------------------------
  // State chips (design review D3/D4)
  // -------------------------------------------------------------------------

  /**
   * Refresh the chips data. Once per open — triage states change on the scale
   * of "the user filed a message", not per keystroke — and strictly in the
   * background: opening NEVER waits on it. Rows first render without chips;
   * if the answer lands while the overlay is still up, the list re-renders
   * and the chips appear. A dead backend, a gone service worker or a non-array
   * answer all fall through the same guard and cost nothing.
   */
  _loadCounts() {
    const seq = ++this._countsFetchSeq;
    TEBus.send('API_CALL', { method: 'GET', path: '/messages/counts' }).then((counts) => {
      if (seq !== this._countsFetchSeq || !Array.isArray(counts)) return;
      this._counts = counts;
      if (this._open) this._renderList();
    });
  },

  /**
   * The counts as { byId, byName } maps, or null while there is nothing to
   * look up. byName only holds entries that carry no conversation id (messages
   * saved before ids were captured), and only names the CURRENT list shows
   * exactly once: a name two rows share cannot say which of them the saved
   * messages belong to — the same refusal as saved-badges.js, because two
   * Martin Duponts must not share one triage state.
   */
  _chipLookup() {
    if (!Array.isArray(this._counts) || !this._counts.length) return null;

    const byId = new Map();
    const byName = new Map();
    for (const entry of this._counts) {
      if (!entry || typeof entry !== 'object') continue;
      if (entry.teamsConversationId) byId.set(entry.teamsConversationId, entry);
      else if (entry.chatName) byName.set(entry.chatName, entry);
    }

    const seen = new Map();
    for (const row of this._items) {
      if (row.kind === 'section') continue;
      seen.set(row.label, (seen.get(row.label) || 0) + 1);
    }
    for (const [name, times] of seen) if (times > 1) byName.delete(name);

    return { byId, byName };
  },

  /**
   * The chips for one row: one per flag present, in the FIXED order the whole
   * system uses (D3) — action > read_later > waiting_reply > saved — plus the
   * grey "saved" chip only when some saved messages carry no flag at all. The
   * cap at 4 is today a tautology (four kinds, one chip each) but it is the
   * written rule, and it holds if the flag vocabulary ever grows.
   */
  _chipsFor(row, lookup) {
    // A section is not a conversation: no triage state, whatever its title.
    if (row.kind === 'section') return [];
    const entry = (row.id && lookup.byId.get(row.id)) || lookup.byName.get(row.label);
    if (!entry) return [];

    const flags = entry.flagCounts || {};
    const chips = [];
    if (flags.action > 0) chips.push('action');
    if (flags.read_later > 0) chips.push('read_later');
    if (flags.waiting_reply > 0) chips.push('waiting_reply');

    const flagged = Object.values(flags).reduce((sum, n) => sum + (Number(n) || 0), 0);
    if ((entry.count || 0) > flagged) chips.push('saved');

    return chips.slice(0, 4);
  },

  // -------------------------------------------------------------------------
  // Overlay
  // -------------------------------------------------------------------------

  toggle() {
    if (this._open) this.close();
    else this.open();
  },

  open() {
    if (!this._injected) this.init();
    if (this._open) return;

    this._restoreFocusTo = document.activeElement;
    // Snapshot the rail once, on open: a list that re-sorts itself under the
    // user's cursor while they are aiming at a row is worse than a stale one.
    this._items = this._collect();
    // Fire-and-forget, after the snapshot so the ambiguous-name rule in
    // _chipLookup judges against the list actually shown (see _loadCounts).
    this._loadCounts();
    this._input.value = '';
    this._applyFilter('');

    this._open = true;
    this._host.setAttribute('data-te-open', '');
    setTimeout(() => this._input.focus({ preventScroll: true }), 0);
  },

  close() {
    if (!this._open) return;
    this._open = false;
    this._host.removeAttribute('data-te-open');

    const previous = this._restoreFocusTo;
    this._restoreFocusTo = null;
    if (previous && typeof previous.focus === 'function' && previous.isConnected) {
      previous.focus({ preventScroll: true });
    }
  },

  _move(delta) {
    const total = this._filtered.length;
    if (!total) return;
    this._select((((this._selected + delta) % total) + total) % total);
  },

  _select(index) {
    if (!this._filtered.length) return;
    this._selected = Math.max(0, Math.min(index, this._filtered.length - 1));
    this._renderSelection();
  },

  _confirm() {
    const row = this._filtered[this._selected];
    if (!row) return;
    if (row.kind === 'section') {
      this._expandInPlace(row);
      return;
    }
    this.close();
    if (row.hidden) this._activateHidden(row);
    else this._activate(row);
  },

  /**
   * The list as `open()` builds it (task 031): the rendered rows, seeded into
   * the ledger first, then the collapsed sections and their known members,
   * sorted together.
   *
   * Seeding here is part C of task 031. The snapshot IS a rail read, and until
   * this date `open()` sorted on the ledger while ignoring the fresh `row.at`
   * it had just read: a `datetime` that changed since the last poll — the poll
   * is debounced, and throttled further in a background tab — was not yet in
   * the ledger, and the overlay opened on the old order. Feeding the rows to
   * `_seedFromRail()` costs nothing and closes that window. Same guard as the
   * poll: nothing is recorded that was not read from the DOM.
   */
  _collect() {
    const rendered = this._readRail();
    this._seedFromRail(rendered, Date.now() < this._settleUntil);
    return this._sort(rendered.concat(this._readHidden(rendered)));
  },

  /**
   * Rebuild the list in place, keeping the overlay open and the filter text
   * as typed; the selection goes back to the first row of the new list.
   */
  _rebuild() {
    if (!this._open) return;
    this._items = this._collect();
    this._applyFilter(this._input.value);
    this._input.focus({ preventScroll: true });
  },

  /**
   * Enter on a section row (task 031, part A): expand it where it stands and
   * relist. Teams renders the rows on expand, with their own dates, and the
   * rebuild reads them like any other — that is the honest answer to "who
   * talked to me last in there".
   */
  _expandInPlace(row) {
    if (this._expandWait) return;
    const section = this._resolveSection(row);
    if (!section) {
      console.warn(TE_CONFIG.LOG_PREFIX, 'Quick switcher: section header is gone:', row.label);
      return;
    }
    this._expandSection(section).then((landed) => {
      if (!landed) {
        console.warn(TE_CONFIG.LOG_PREFIX, 'Quick switcher: section rendered no rows:', row.label);
      }
      this._rebuild();
    });
  },

  /**
   * Open a conversation the rail does not render (task 031, part B).
   *
   * THE ONE PLACE that knows how a hidden row is opened. Today: expand its
   * section (the part A gesture), wait for the row with that id to render —
   * the same bounded wait — then click it exactly as `_activate()` does. Teams'
   * deep-link shape for "open this conversation" is being measured (the one
   * jump-to-message.js uses needs a message id) and is not guessed here; when
   * it is known, this function is what a URL route replaces, and the listing
   * does not move.
   *
   * The section stays expanded afterwards, as it would after a human opened a
   * chat in it. If the row never renders — a long section is virtualised, or
   * the map entry is a ghost of a chat Teams no longer has — the section is
   * left expanded, one [TE] line names the label, and nothing else happens.
   */
  _activateHidden(row) {
    if (this._expandWait) return;
    const section = this._resolveSection(row);
    if (!section) {
      console.warn(TE_CONFIG.LOG_PREFIX, 'Quick switcher: section header is gone:', row.label);
      return;
    }
    const rendered = () => this._readRail().find((candidate) => candidate.id === row.id)?.el || null;
    this._expandSection(section, rendered).then((element) => {
      if (!element) {
        console.warn(
          TE_CONFIG.LOG_PREFIX,
          'Quick switcher: conversation did not render after expanding its section:',
          row.label,
        );
        return;
      }
      this._activate({ ...row, el: element, hidden: false });
    });
  },

  /**
   * Expand a section header and resolve with what `ready()` returns once it is
   * truthy — by default, any row rendered under the header — or with null
   * after TE_CONFIG.SECTION_EXPAND_TIMEOUT_MS. The rail is watched with a
   * MutationObserver rather than polled: rows land asynchronously and the
   * observer sees them the moment they do.
   *
   * The click goes to the same target `_activate()` uses on a row — the
   * header's layout — and is skipped when the section is already expanded: a
   * click on an expanded header would COLLAPSE it.
   */
  _expandSection(section, ready) {
    const test = ready || (() => section.querySelector('[role="group"] [role="treeitem"]'));
    const expanded = () => section.getAttribute('aria-expanded') === 'true';

    return new Promise((resolve) => {
      const check = () => {
        if (!expanded()) return false;
        const hit = test();
        if (!hit) return false;
        this._cancelExpandWait();
        resolve(hit);
        return true;
      };

      if (check()) return;

      const rail = document.querySelector(TE_SELECTORS.CHAT_LIST) || section;
      const observer = new MutationObserver(check);
      observer.observe(rail, {
        childList: true,
        subtree: true,
        attributes: true,
        attributeFilter: ['aria-expanded'],
      });
      const timer = setTimeout(() => {
        this._cancelExpandWait();
        resolve(null);
      }, TE_CONFIG.SECTION_EXPAND_TIMEOUT_MS);
      this._expandWait = { observer, timer };

      if (!expanded()) {
        const target = section.querySelector('.fui-TreeItemLayout__main') || section;
        target.click();
      }
    });
  },

  _cancelExpandWait() {
    if (!this._expandWait) return;
    this._expandWait.observer.disconnect();
    clearTimeout(this._expandWait.timer);
    this._expandWait = null;
  },

  /**
   * Open a conversation by clicking its own rail row.
   *
   * Deliberately not a URL: Teams' deep-link shape for "open this conversation"
   * is one more thing this project cannot verify without a tenant, whereas the
   * row is right there and already carries Teams' own navigation. The row may
   * have been re-rendered since the overlay opened, so it is looked up again by
   * id first.
   */
  _activate(row) {
    // Derived: the switcher opens the conversation, it does not read it. The
    // next poll sees the view change and records the last message's own date.
    this._record(row.id, Date.now(), 'derived');

    const element = this._resolveRow(row);
    if (!element) {
      console.warn(TE_CONFIG.LOG_PREFIX, 'Quick switcher: conversation row is gone:', row.label);
      return;
    }
    const target = element.querySelector('.fui-TreeItemLayout__main') || element;
    target.click();
    console.log(TE_CONFIG.LOG_PREFIX, 'Quick switcher opened:', row.label);
  },

  _resolveRow(row) {
    if (row.el?.isConnected) return row.el;
    if (!row.id) return null;
    return this._readRail().find((candidate) => candidate.id === row.id)?.el || null;
  },

  /** "now", "5m", "3h", "2d" — no locale, no Intl, no surprises. */
  _relative(timestamp) {
    if (!timestamp) return '';
    const delta = Date.now() - timestamp;
    if (delta < 60000) return 'now';
    if (delta < 3600000) return `${Math.floor(delta / 60000)}m`;
    if (delta < 86400000) return `${Math.floor(delta / 3600000)}h`;
    return `${Math.floor(delta / 86400000)}d`;
  },

  _build() {
    const host = document.createElement('div');
    host.className = 'te-quick-switcher';
    host.style.cssText = 'position:fixed;top:0;left:0;width:0;height:0;z-index:2147483647;';
    this._host = host;

    const shadow = host.attachShadow({ mode: 'closed' });
    this._shadow = shadow;

    const style = document.createElement('style');
    style.textContent = `
      :host { display: none; }
      :host([data-te-open]) { display: block; }
      .backdrop {
        position: fixed;
        inset: 0;
        background: rgba(17, 17, 24, 0.55);
      }
      .panel {
        position: fixed;
        top: 12vh;
        left: 50%;
        transform: translateX(-50%);
        width: min(560px, 92vw);
        max-height: 68vh;
        display: flex;
        flex-direction: column;
        background: #ffffff;
        color: #242424;
        border-radius: 8px;
        box-shadow: 0 16px 48px rgba(0, 0, 0, 0.35);
        overflow: hidden;
        font-family: "Segoe UI", system-ui, sans-serif;
        font-size: 14px;
      }
      /* The accent underline carries the border so the counter sits inside it
         (mock 4b): the whole top strip reads as one input. */
      .input-row {
        display: flex;
        align-items: center;
        gap: 10px;
        padding: 14px 16px;
        border-bottom: 2px solid #6264a7;
      }
      .input {
        flex: 1;
        min-width: 0;
        border: none;
        padding: 0;
        font: inherit;
        font-size: 16px;
        color: inherit;
        background: transparent;
        outline: none;
      }
      .count {
        flex: none;
        font-size: 12px;
        color: #767676;
        /* "9 / 12" -> "10 / 12" without the digits shimmying sideways. */
        font-variant-numeric: tabular-nums;
      }
      .list {
        overflow-y: auto;
        padding: 4px 0;
      }
      .row {
        display: flex;
        align-items: center;
        gap: 8px;
        padding: 8px 16px;
        cursor: pointer;
      }
      .row[aria-selected="true"] { background: rgba(98, 100, 167, 0.16); }
      .dot {
        flex: none;
        width: 8px;
        height: 8px;
        border-radius: 50%;
        background: transparent;
      }
      .row[data-te-unread="true"] .dot { background: #6264a7; }
      /* Task 031: a collapsed section's row, and a conversation it hides. */
      .caret {
        flex: none;
        width: 8px;
        font-size: 11px;
        line-height: 8px;
        color: #616161;
        text-align: center;
      }
      .row[data-te-hidden="true"] .name { opacity: 0.7; }
      /* Triage state chips (D3/D4): rounded squares, 2.5px corners — NEVER a
         circle, the circle stays Teams' native vocabulary (the unread dot
         right next to them). Same colors as .te-chat-chip-* in the rail. */
      .chips { flex: none; display: flex; gap: 2px; }
      .chip { width: 8px; height: 8px; border-radius: 2.5px; }
      .chip[data-te-flag="action"] { background: #d9534f; }
      .chip[data-te-flag="read_later"] { background: #f0ad4e; }
      .chip[data-te-flag="waiting_reply"] { background: #22c55e; }
      .chip[data-te-flag="saved"] { background: #999; }
      .name {
        flex: 1;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
      }
      /* Explicit weight: <b> only defaults to "bolder", which depends on the
         weight Teams' font stack resolved for the row. */
      .name b { font-weight: 700; }
      .team, .when {
        flex: none;
        color: #616161;
        font-size: 12px;
      }
      .empty, .hint {
        padding: 12px 16px;
        color: #616161;
        font-size: 12px;
      }
      .empty { display: none; }
      .hint {
        border-top: 1px solid #e0e0e0;
        display: flex;
        align-items: center;
        gap: 14px;
      }
      kbd {
        background: #f5f5f5;
        border: 1px solid #ddd;
        border-radius: 3px;
        padding: 1px 5px;
        font-size: 11px;
        font-family: monospace;
      }
      @media (prefers-color-scheme: dark) {
        .panel { background: #292929; color: #f5f5f5; }
        /* Accent keeps its dark twin (#7b7ec9, the token table's pair) so the
           underline stays the panel's one brand mark instead of vanishing. */
        .input-row { border-color: #7b7ec9; }
        .hint { border-color: #3d3d3d; }
        .team, .when, .empty, .hint, .caret { color: #adadad; }
        .count { color: #9a9a9a; }
        kbd { background: #3d3d3d; border-color: #4d4d4d; }
      }
    `;
    shadow.appendChild(style);

    const backdrop = document.createElement('div');
    backdrop.className = 'backdrop';
    backdrop.addEventListener('click', () => this.close());
    shadow.appendChild(backdrop);

    const panel = document.createElement('div');
    panel.className = 'panel';
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-modal', 'true');
    panel.setAttribute('aria-label', 'Recent conversations');

    const inputRow = document.createElement('div');
    inputRow.className = 'input-row';

    const input = document.createElement('input');
    input.className = 'input';
    input.type = 'text';
    input.placeholder = 'Jump to a conversation…';
    input.setAttribute('aria-label', 'Filter conversations');
    input.addEventListener('input', () => this._applyFilter(input.value));
    this._input = input;
    inputRow.appendChild(input);

    // "n / total" — how much of the list the query kept. Lives in the input
    // row (mock 4b) so the eye reads query and effect in one sweep.
    const count = document.createElement('span');
    count.className = 'count';
    this._count = count;
    inputRow.appendChild(count);

    panel.appendChild(inputRow);

    const list = document.createElement('div');
    list.className = 'list';
    list.setAttribute('role', 'listbox');
    list.addEventListener('click', (event) => {
      const row = event.target.closest?.('.row');
      if (!row) return;
      const index = Number(row.getAttribute('data-te-index'));
      if (!Number.isInteger(index)) return;
      this._selected = index;
      this._confirm();
    });
    this._list = list;
    panel.appendChild(list);

    const empty = document.createElement('div');
    empty.className = 'empty';
    this._empty = empty;
    panel.appendChild(empty);

    // Real <kbd> elements, not glyphs in a string: keys look like keys.
    const hint = document.createElement('div');
    hint.className = 'hint';
    for (const [keys, action] of [
      [['↑', '↓'], 'navigate'],
      [['Enter'], 'open'],
      [['Esc'], 'close'],
    ]) {
      const group = document.createElement('span');
      for (const key of keys) {
        const kbd = document.createElement('kbd');
        kbd.textContent = key;
        group.appendChild(kbd);
        group.appendChild(document.createTextNode(' '));
      }
      group.appendChild(document.createTextNode(action));
      hint.appendChild(group);
    }
    panel.appendChild(hint);

    shadow.appendChild(panel);
    document.body.appendChild(host);
  },

  /** Rows are built node by node: nothing from Teams is ever parsed as HTML. */
  _renderList() {
    this._list.textContent = '';

    const lookup = this._chipLookup();

    this._filtered.forEach((row, index) => {
      const element = document.createElement('div');
      element.className = 'row';
      element.setAttribute('role', 'option');
      element.setAttribute('data-te-index', String(index));
      element.setAttribute('data-te-unread', String(row.unread));
      element.setAttribute('data-te-kind', row.kind);
      if (row.id) element.setAttribute('data-te-id', row.id);
      if (row.folder) element.setAttribute('data-te-folder', row.folder);
      if (row.hidden) element.setAttribute('data-te-hidden', 'true');

      // A section row wears a ▸ where a conversation wears its unread dot:
      // same slot, same width, and it reads as "expands" rather than "opens".
      const dot = document.createElement('span');
      dot.className = row.kind === 'section' ? 'caret' : 'dot';
      if (row.kind === 'section') dot.textContent = '\u25B8';
      element.appendChild(dot);

      // Chips between the dot and the name (mock 4b). No container when there
      // are none: an empty flex child would still eat one row gap and push
      // chip-less names out of line for nothing.
      const chips = lookup ? this._chipsFor(row, lookup) : [];
      if (chips.length) {
        const box = document.createElement('span');
        box.className = 'chips';
        for (const flag of chips) {
          const chip = document.createElement('span');
          chip.className = 'chip';
          chip.setAttribute('data-te-flag', flag);
          box.appendChild(chip);
        }
        element.appendChild(box);
      }

      const name = document.createElement('span');
      name.className = 'name';
      this._renderName(name, row.label, this._matchRanges(row.label, this._tokens));
      element.appendChild(name);

      // The .team slot says what the row IS when it is not a plain rendered
      // conversation: "section" for a collapsed section, "in <section> ·
      // collapsed" for a conversation the rail does not render.
      const context =
        row.kind === 'section'
          ? 'section'
          : row.hidden
            ? `in ${row.parent} \u00B7 collapsed`
            : row.parent;
      if (context) {
        const team = document.createElement('span');
        team.className = 'team';
        team.textContent = context;
        element.appendChild(team);
      }

      // A section has no date of its own; a hidden row shows the ledger's,
      // which is exactly how stale what the switcher knows about it is.
      if (row.kind !== 'section') {
        const when = document.createElement('span');
        when.className = 'when';
        when.textContent = this._relative(this._timestampOf(row.id));
        element.appendChild(when);
      }

      this._list.appendChild(element);
    });

    this._count.textContent = `${this._filtered.length} / ${this._items.length}`;

    this._empty.style.display = this._filtered.length ? 'none' : 'block';
    this._empty.textContent = this._items.length
      ? 'No conversation matches.'
      : 'No conversation found in the Teams list.';

    this._renderSelection();
  },

  _renderSelection() {
    const rows = this._list.querySelectorAll('.row');
    rows.forEach((row, index) => {
      const selected = index === this._selected;
      row.setAttribute('aria-selected', String(selected));
      if (selected && typeof row.scrollIntoView === 'function') {
        row.scrollIntoView({ block: 'nearest' });
      }
    });
  },
};

module.exports = TEQuickSwitcher;
