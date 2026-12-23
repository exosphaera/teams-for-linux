'use strict';

const { describe, it } = require('node:test');
const assert = require('node:assert');

// The same entry the preload registers: it sets the TE_* globals the copied
// files read. init() is not called here, it needs a document.
require('../../app/browser/tools/te/index');

const { TEHotkeys, TEQuickSwitcher } = globalThis;

describe('TEHotkeys.parseList', () => {
	it('parses a list of combinations', () => {
		assert.deepStrictEqual(TEHotkeys.parseList(['Ctrl+K', 'Ctrl+Shift+K']), [
			{ ctrl: true, shift: false, alt: false, meta: false, key: 'K' },
			{ ctrl: true, shift: true, alt: false, meta: false, key: 'K' },
		]);
	});

	it('accepts a bare string, as stored before the list existed', () => {
		assert.deepStrictEqual(TEHotkeys.parseList('Ctrl+K'), [
			{ ctrl: true, shift: false, alt: false, meta: false, key: 'K' },
		]);
	});

	it('disables the shortcut on an empty value', () => {
		assert.deepStrictEqual(TEHotkeys.parseList(''), []);
		assert.deepStrictEqual(TEHotkeys.parseList([]), []);
		assert.deepStrictEqual(TEHotkeys.parseList(null), []);
	});
});

describe('TEQuickSwitcher._supersedes', () => {
	const observed = (ts) => ({ ts, source: 'observed' });
	const derived = (ts) => ({ ts, source: 'derived' });

	it('replaces nothing stored', () => {
		assert.strictEqual(TEQuickSwitcher._supersedes(undefined, derived(10), false), true);
	});

	it('lets observed replace derived, even downward', () => {
		assert.strictEqual(TEQuickSwitcher._supersedes(derived(20), observed(10), false), true);
	});

	it('moves forward only within the same provenance', () => {
		assert.strictEqual(TEQuickSwitcher._supersedes(observed(10), observed(20), false), true);
		assert.strictEqual(TEQuickSwitcher._supersedes(observed(20), observed(10), true), false);
	});

	it('lets derived replace observed only when live and strictly newer', () => {
		assert.strictEqual(TEQuickSwitcher._supersedes(observed(10), derived(20), true), true);
		assert.strictEqual(TEQuickSwitcher._supersedes(observed(10), derived(20), false), false);
		assert.strictEqual(TEQuickSwitcher._supersedes(observed(20), derived(20), true), false);
	});
});

describe('TEQuickSwitcher._parseAbsolute', () => {
	it('accepts an ISO timestamp', () => {
		assert.strictEqual(
			TEQuickSwitcher._parseAbsolute('2026-09-18T10:00:00.000Z'),
			Date.parse('2026-09-18T10:00:00.000Z'),
		);
	});

	it('refuses a rendered label and anything not a string', () => {
		assert.strictEqual(TEQuickSwitcher._parseAbsolute('Hier'), 0);
		assert.strictEqual(TEQuickSwitcher._parseAbsolute('12:30'), 0);
		assert.strictEqual(TEQuickSwitcher._parseAbsolute(null), 0);
	});
});
