"use strict";

/**
 * TEHotkeys — the one keyboard matcher (task 029).
 *
 * Two features listen for combinations in the page: the quick switcher
 * (task 027) and the sidebar toggle (task 029). They were built at different
 * times and the second one was a Chrome command, which is why the rules below
 * only ever existed inside content/quick-switcher.js. They are extracted here
 * rather than copied, because two keyboard matchers are two matchers that
 * drift: the composer guard was narrowed once already (the 027 amendment), and
 * a second copy would have kept the old rule.
 *
 * Deliberately NOT a feature module: no init(), no state, no listener. It is a
 * function library on a singleton — the shape TEDebounce has in config.js —
 * and every caller owns its own combinations, its own storage key and its own
 * keydown listener. Sharing the STATE would couple the two features' settings
 * together, which is precisely what they must not be.
 *
 * ---------------------------------------------------------------------------
 * What a "combination" is here
 * ---------------------------------------------------------------------------
 * A written string ("Ctrl+Shift+K", "Alt+Space") parsed into
 * `{ ctrl, shift, alt, meta, key }`. The written form is what the settings
 * view stores and shows; the parsed form is what a keydown is compared
 * against. Chrome's own shortcut UI spells them the same way, which is the
 * point: a user reading chrome://extensions/shortcuts and a user reading TE's
 * settings see one notation.
 */
const TEHotkeys = {
  /**
   * Parse a configured value — a list of combinations, or a single string —
   * into comparable combos. Unusable entries are dropped, so one bad
   * combination never costs the user the others, and duplicates are collapsed.
   */
  parseList(value) {
    const raw = Array.isArray(value) ? value : [value];
    const combos = [];
    const seen = new Set();
    for (const entry of raw) {
      const combo = this.parse(entry);
      if (!combo) continue;
      const key = `${combo.ctrl}|${combo.shift}|${combo.alt}|${combo.meta}|${combo.key}`;
      if (seen.has(key)) continue;
      seen.add(key);
      combos.push(combo);
    }
    return combos;
  },

  /**
   * Parse "Ctrl+Shift+K" into a comparable combo, or null when the value is
   * unusable.
   *
   * A combo with no Ctrl/Alt/Meta is REFUSED on purpose: bound to a bare letter
   * (or Shift+letter) the feature would fire every time the user types that
   * letter into Teams, and there would be no way back except editing storage.
   */
  parse(value) {
    if (typeof value !== 'string' || !value.trim()) return null;

    const combo = { ctrl: false, shift: false, alt: false, meta: false, key: '' };
    for (const raw of value.split('+')) {
      const part = raw.trim();
      if (!part) continue;
      switch (part.toLowerCase()) {
        case 'ctrl':
        case 'control':
          combo.ctrl = true;
          break;
        case 'shift':
          combo.shift = true;
          break;
        case 'alt':
        case 'option':
          combo.alt = true;
          break;
        case 'meta':
        case 'cmd':
        case 'command':
          combo.meta = true;
          break;
        default:
          combo.key = this.normalizeKey(part);
      }
    }

    if (!combo.key) return null;
    if (!combo.ctrl && !combo.alt && !combo.meta) return null;
    return combo;
  },

  /**
   * Single characters compare case-insensitively; named keys stay as they are.
   * The space bar is the one key whose event value (" ") and whose written name
   * ("Space", as Chrome's own shortcut UI spells it) differ — without this the
   * two sides never meet and an "Alt+Space" binding silently does nothing.
   */
  normalizeKey(key) {
    if (typeof key !== 'string' || !key) return '';
    if (key === ' ' || key.toLowerCase() === 'space') return 'Space';
    return key.length === 1 ? key.toUpperCase() : key;
  },

  /** Does this keydown carry exactly this combination? No guard applied. */
  matches(combo, event) {
    return (
      event.ctrlKey === combo.ctrl &&
      event.shiftKey === combo.shift &&
      event.altKey === combo.alt &&
      event.metaKey === combo.meta &&
      this.normalizeKey(event.key) === combo.key
    );
  },

  /**
   * Does this keydown fire one of these combinations, text-entry guard
   * included? The answer a feature's keydown handler acts on.
   *
   * The guard is evaluated once per call rather than per combo: reading the
   * selection walks the DOM, and this runs on every keystroke in Teams.
   */
  matchesAny(combos, event) {
    if (!combos || !combos.length) return false;
    const selecting = this.inTextEntry(event.target);
    return combos.some(
      (combo) => this.matches(combo, event) && !(selecting && this.yieldsToTextEntry(combo)),
    );
  },

  /**
   * The text entry the event happened in, or null.
   *
   * The composer first, through the selector the rest of the extension already
   * uses; then the generic shapes, because Teams also puts the user in a
   * search field, a rename box or a poll form.
   */
  textEntryElement(target) {
    if (!target || typeof target.closest !== 'function') return null;
    if (TE_SELECTORS.COMPOSER_INPUT) {
      const composer = target.closest(TE_SELECTORS.COMPOSER_INPUT);
      if (composer) return composer;
    }
    return target.closest('input, textarea, [contenteditable]:not([contenteditable="false"])');
  },

  /** The element a selection boundary sits in — an anchor is often a text node. */
  _ownerElement(node) {
    if (!node) return null;
    return node.nodeType === 1 ? node : node.parentElement || null;
  },

  /**
   * Is text actually SELECTED inside this text entry?
   *
   * A collapsed caret does not count, and that asymmetry is the whole point:
   * Teams' Ctrl+K on a collapsed caret only opens an insert-link dialog with
   * no text to wrap, so yielding there buys the least and costs the most —
   * opening the switcher from inside the composer is a frequent gesture.
   *
   * Two shapes, two mechanisms:
   *   - <input>/<textarea>: selectionStart/selectionEnd, read defensively.
   *     On an input whose type does not support text selection (email, number,
   *     checkbox…) the read throws in some engines and answers null in others.
   *     This runs inside a keydown handler; a throw would take the whole
   *     hotkey path down with it.
   *   - contenteditable: window.getSelection() is DOCUMENT-WIDE, so a
   *     selection sitting anywhere else on the page would otherwise speak for
   *     the composer. The anchor must be inside the element that matched.
   */
  selectionWithin(el) {
    if (!el) return false;

    const tag = typeof el.tagName === 'string' ? el.tagName.toLowerCase() : '';
    if (tag === 'input' || tag === 'textarea') {
      try {
        const start = el.selectionStart;
        const end = el.selectionEnd;
        return typeof start === 'number' && typeof end === 'number' && start !== end;
      } catch (_) {
        return false;
      }
    }

    let sel = null;
    try {
      sel = typeof window.getSelection === 'function' ? window.getSelection() : null;
    } catch (_) {
      return false;
    }
    // isCollapsed, never rangeCount: a caret still reports one range.
    if (!sel || sel.isCollapsed || !sel.rangeCount) return false;

    const anchor = this._ownerElement(sel.anchorNode);
    if (!anchor) return false;
    if (anchor === el) return true;
    return typeof el.contains === 'function' && el.contains(anchor);
  },

  /**
   * Does a text entry hold the keyboard in a way the guard must respect?
   *
   * Narrowed by the 027 amendment (2026-09-18): being IN a text entry is no
   * longer enough — the entry must hold a non-collapsed selection. A caret
   * merely roaming in the composer, or an empty composer, no longer stands a
   * shortcut down.
   */
  inTextEntry(target) {
    return this.selectionWithin(this.textEntryElement(target));
  },

  /**
   * Does this combination stand down inside a text entry?
   *
   * Ctrl+<letter> with nothing else is the family an editor binds to its own
   * actions — Teams puts "insert link" on Ctrl+K, and bold and italic next to
   * it. Both features this rule serves are NAVIGATION gestures (open the
   * recent-conversations overlay, open the panel), and navigation is never
   * what someone wants mid-sentence, so yielding there costs the feature
   * nothing and guarantees a Teams shortcut already in someone's fingers is
   * not taken away from them. Every other shape (a second modifier, Alt, Meta,
   * a named key) is intercepted everywhere, which is what keeps Ctrl+Shift+K
   * working inside the composer as the switcher's way out.
   *
   * That reasoning still holds, and the 027 amendment narrowed WHEN it
   * applies, not WHICH shapes it covers: "mid-sentence" turned out to mean
   * "with text selected", not "with a caret somewhere in the box". The
   * narrowing lives in inTextEntry(); this predicate is deliberately
   * unchanged.
   *
   * Note what this does NOT buy the sidebar's Ctrl+E (task 029): Teams' own
   * Ctrl+E is "go to search", a WINDOW-level shortcut with no text entry to
   * yield inside of. The guard only ever hands a combination back to an
   * editor; it cannot hand one back to the application. That trade is recorded
   * in docs/tasks/029-sidebar-page-hotkey.md and docs/manual-ops.md.
   */
  yieldsToTextEntry(combo) {
    return combo.ctrl && !combo.shift && !combo.alt && !combo.meta && combo.key.length === 1;
  },
};

module.exports = TEHotkeys;
