"use strict";

const TEContext = {
  /** @returns {'chat'|'channel'|'unknown'} */
  getViewType() {
    if (document.querySelector('[data-tid="channel-pane-viewport"]')) return 'channel';
    if (document.querySelector('[data-tid="message-pane-list-viewport"]')) return 'chat';
    return 'unknown';
  },

  /** Get current conversation name */
  getChatName() {
    const channelTitle = document.querySelector(TE_SELECTORS.CHANNEL_TITLE);
    if (channelTitle) return channelTitle.textContent.trim();
    const chatTitle = document.querySelector(TE_SELECTORS.CHAT_TITLE);
    if (chatTitle) return chatTitle.textContent.trim();
    return 'Unknown';
  },

  /** Get conversation ID for current view */
  getConversationId() {
    // Chat: from send button data-track-thread-id
    const sendBtn = document.querySelector('[data-track-thread-id]');
    if (sendBtn) return sendBtn.getAttribute('data-track-thread-id');
    // Channel: from active sidebar item (level 3)
    const level3Items = document.querySelectorAll('[role="treeitem"][aria-level="3"]');
    for (const item of level3Items) {
      const tabster = item.getAttribute('data-tabster') || '';
      if (tabster.includes('LeftRailSelectedItem')) {
        const val = item.getAttribute('data-fui-tree-item-value') || '';
        const pipe = val.lastIndexOf('|');
        return pipe >= 0 ? val.substring(pipe + 1) : '';
      }
    }
    return '';
  },

  /** Get viewport element for MutationObserver */
  getViewport() {
    return document.querySelector(TE_SELECTORS.CHANNEL_VIEWPORT)
      || document.querySelector('[data-tid="message-pane-list-viewport"]');
  },

  /** Get message container from an element (closest ancestor) */
  getContainer(el) {
    // Chat: chat-pane-item
    const chatContainer = el.closest(TE_SELECTORS.MESSAGE_CONTAINER);
    if (chatContainer) return chatContainer;
    // Channel: data-mid element inside channel-pane-message
    const midEl = el.closest('[data-mid]');
    if (midEl && midEl.closest(TE_SELECTORS.CHANNEL_MESSAGE)) return midEl;
    return null;
  },

  /** Extract data-mid from a container */
  getMid(container) {
    if (!container) return '';
    // Channel: data-mid is directly on the container
    const directMid = container.getAttribute('data-mid');
    if (directMid) return directMid;
    // Chat: data-mid is on the message body child
    const body = container.querySelector(TE_SELECTORS.MESSAGE_BODY);
    return body?.getAttribute('data-mid') || '';
  },

  /** Get message body element */
  getBody(container) {
    if (!container) return null;
    // Channel: message-body is a child of the data-mid element
    const channelBody = container.querySelector('[data-tid="message-body"]');
    if (channelBody) return channelBody;
    // Chat: MESSAGE_BODY selector
    return container.querySelector(TE_SELECTORS.MESSAGE_BODY);
  },

  /** Get author name */
  getAuthor(container) {
    if (!container) return 'Unknown';
    // Chat: message-author-name
    const chatAuthor = container.querySelector(TE_SELECTORS.MESSAGE_AUTHOR);
    if (chatAuthor) return chatAuthor.textContent.trim();
    // Channel: author span has id="author-{mid}"
    const mid = container.getAttribute('data-mid');
    if (mid) {
      const authorEl = document.getElementById('author-' + mid);
      if (authorEl) return authorEl.textContent.trim();
    }
    return 'Unknown';
  },

  /** Get timestamp */
  getTimestamp(container) {
    if (!container) return '';
    const timeEl = container.querySelector('[data-tid="timestamp"]') || container.querySelector('time');
    if (!timeEl) return '';
    return timeEl.getAttribute('datetime') || timeEl.textContent.trim();
  },

  /** Detect own message */
  isMine(container) {
    if (!container) return false;
    return !!container.querySelector('.fui-ChatMyMessage__body')
      || container.classList.contains('fui-ChatMyMessage__body')
      || !!container.closest('.fui-ChatMyMessage__body');
  },

  /** Get all visible message elements with data-mid (both chat and channel) */
  getAllMidElements() {
    const chatBodies = document.querySelectorAll(TE_SELECTORS.MESSAGE_BODY + '[data-mid]');
    const channelMids = document.querySelectorAll(TE_SELECTORS.CHANNEL_MESSAGE + ' [data-mid]');
    return { chatBodies: [...chatBodies], channelMids: [...channelMids] };
  },

  // ==========================================================================
  //  Left-rail rows
  //
  //  TEExtractor (Monitoring tab) and TENotifications (Chrome notifications)
  //  both walk the rail and both have to answer the same two questions: is
  //  this row a conversation, and is it unread. They used to answer them
  //  separately and both got it wrong the same way — see UNREAD_CHAT in
  //  config.js for the measurement. One implementation now, so a repair lands
  //  in both places at once.
  // ==========================================================================

  /** Every shape Teams gives a rail row, in one selector. */
  RAIL_ROW_SELECTOR: '[role="treeitem"], [role="listitem"], li',

  /**
   * Thread-id suffixes a real conversation carries (CLAUDE.md). Anything else
   * with an id is an app surface, not something the user reads messages in.
   */
  RAIL_THREAD_SUFFIXES: ['@unq.gbl.spaces', '@thread.v2', '@thread.tacv2'],

  /**
   * Numeric unread badge. Read ONLY once the row is already known unread, so
   * the loose `[class*=…]` matching cannot invent an unread state of its own —
   * that is what keeps the Quick views' numeric `.fui-Badge` harmless.
   */
  RAIL_COUNT_SELECTOR:
    '[data-tid="unread-badge"], [class*="badge"], [class*="Badge"], [class*="unread"]',

  /**
   * Conversation id of a rail row: data-fui-tree-item-value is a folder path
   * and the id is whatever follows the LAST pipe. '' when the row has none.
   */
  railConversationId(row) {
    const value = (row?.getAttribute('data-fui-tree-item-value') || '').trim();
    if (!value) return '';
    const pipe = value.lastIndexOf('|');
    return (pipe >= 0 ? value.substring(pipe + 1) : value).trim();
  },

  /**
   * Whether a rail row is a conversation at all.
   *
   * The "Quick views" rows (Mentions, Followed threads) sit at aria-level 2
   * next to real chats, render bold and carry a numeric `.fui-Badge` — they
   * look exactly like something unread and are not conversations. They are
   * told apart the way tests/e2e/lib/teams.js humanChats() does it: by
   * thread-id suffix, which is locale-independent, rather than by name.
   *
   * A row with NO id at all stays in: the rail is full of them (team roots,
   * section headers, rows Teams re-renders without their value yet) and
   * excluding them would silently drop real conversations.
   */
  isRailConversationRow(row) {
    if (!row) return false;
    const id = this.railConversationId(row);
    if (!id) return true;
    return this.RAIL_THREAD_SUFFIXES.some((suffix) => id.endsWith(suffix));
  },

  /** Display name of a rail row, or '' when it has none (separators…). */
  railRowName(row) {
    if (!row) return '';
    const main = row.querySelector('.fui-TreeItemLayout__main');
    const fromMain = main ? main.querySelector('span') || main : null;
    const mainText = fromMain ? fromMain.textContent.trim() : '';
    if (mainText) return mainText;

    const named = row.querySelector(
      '[data-tid="chat-list-item-title"], [class*="title"], h3, h2, span[title]'
    );
    return named ? named.textContent.trim() : '';
  },

  /**
   * Unread count of a rail row: 0 when read, otherwise the number the badge
   * shows (1 when it shows none).
   */
  railUnreadCount(row) {
    if (!this.isRailConversationRow(row)) return 0;
    if (!this.isRailRowUnread(row)) return 0;
    return this._railBadgeCount(row) || 1;
  },

  /**
   * The fallback chain, in order. Every step is locale-independent on purpose:
   * a step that reads displayed text would bring back exactly the bug this
   * replaces (working in English, silent in French).
   *
   *   1. UNREAD_CHAT / UNREAD_CHANNEL — an id token inside aria-labelledby.
   *      The marker Teams actually uses today.
   *   2. UNREAD_DOT — the blue dot, when it really renders. Chats only, so it
   *      cannot stand alone, but it survives a rename of the hidden text nodes.
   *
   * Deliberately NOT in the chain, both measured on the live rail:
   *   - computed font-weight >= 600 on the name. It is a style, it costs a
   *     forced layout on every row of every mutation, and the measurement
   *     contradicts it both ways: unread team rows at weight 400 (false
   *     negatives) and the Quick views at 700 without being unread (false
   *     positives).
   *   - the old `aria-label.startsWith('unread')`. Resurrecting it as a last
   *     resort would restore an English-only path, i.e. a feature that works
   *     for whoever writes the test and not for the person using it.
   */
  isRailRowUnread(row) {
    if (!row) return false;

    if (this._railMatches(row, TE_SELECTORS.UNREAD_CHAT)) return true;
    if (
      this._railMatches(row, TE_SELECTORS.UNREAD_CHANNEL) &&
      this._railChannelTokenIsOwn(row)
    ) {
      return true;
    }

    const dot = this._railFind(row, TE_SELECTORS.UNREAD_DOT);
    if (dot && this._railOwns(row, dot) && dot.getClientRects().length > 0) return true;

    return false;
  },

  /**
   * Whether channel-list-unread-text on `row` describes the row itself.
   *
   * A TEAM row (aria-level 2) carries that token when ONE OF ITS CHANNELS is
   * unread, not when the team is — the channel row below it carries it too.
   * Counting both reports the same unread conversation twice and, for
   * notifications, announces a "message" in a team the user cannot open.
   *
   * Known blind spot, taken on purpose: while a team is COLLAPSED its channel
   * rows are not in the DOM, and the aggregate token is then the only trace of
   * the unread channel — we still drop it. Counting it would make expanding or
   * collapsing a team (a pure UI gesture) flip a conversation between read and
   * unread, which for TENotifications means a Chrome notification for a
   * message nobody sent.
   */
  _railChannelTokenIsOwn(row) {
    if (Number(row.getAttribute('aria-level') || 0) === 2) return false;
    return !this._railWrapsUnreadRow(row);
  },

  /** True when a row nested inside `row` carries an unread token of its own. */
  _railWrapsUnreadRow(row) {
    const nested = row.querySelectorAll(this.RAIL_ROW_SELECTOR);
    for (const child of nested) {
      if (this._railMatches(child, TE_SELECTORS.UNREAD_CHAT)) return true;
      if (this._railMatches(child, TE_SELECTORS.UNREAD_CHANNEL)) return true;
    }
    return false;
  },

  /** Badge number carried by the row itself; 0 when there is none. */
  _railBadgeCount(row) {
    const badge = this._railFind(row, this.RAIL_COUNT_SELECTOR);
    if (!badge || !this._railOwns(row, badge)) return 0;
    const count = parseInt(badge.textContent.trim(), 10);
    return Number.isFinite(count) && count > 0 ? count : 0;
  },

  /** True when `el` belongs to `row` itself rather than to a row nested in it. */
  _railOwns(row, el) {
    if (!el) return false;
    const owner = el.closest(this.RAIL_ROW_SELECTOR);
    return !owner || owner === row;
  },

  /**
   * matches()/querySelector() that survive a bad selector.
   *
   * TE_SELECTORS is user-editable from the Inspector tab — that is the whole
   * point of putting the unread markers there — so a typo must degrade the
   * detection, never throw inside a MutationObserver callback and take the
   * rest of the module down with it.
   */
  _railMatches(row, selector) {
    if (!row || !selector) return false;
    try {
      return row.matches(selector);
    } catch (err) {
      return false;
    }
  },

  _railFind(row, selector) {
    if (!row || !selector) return null;
    try {
      return row.querySelector(selector);
    } catch (err) {
      return null;
    }
  },
};

module.exports = TEContext;
