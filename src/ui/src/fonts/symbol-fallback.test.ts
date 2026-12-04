import { afterEach, expect, it } from 'vitest';
import {
	loadSymbolFallbackCss,
	symbolFallbackSettled,
	withSymbolFallback,
} from './symbol-fallback';
import { SYMBOL_FALLBACK_CSS } from './symbol-fallback-css';

afterEach(() => document.getElementById('ooxml-symbol-fallback')?.remove());

it('keeps Georgia first and supplies symbols before the generic fallback, offline', async () => {
	expect(withSymbolFallback('"Georgia", serif')).toBe('"Georgia", "OOXML Noto Symbols", serif');
	await symbolFallbackSettled();
	expect(document.getElementById('ooxml-symbol-fallback')?.textContent).toBe(SYMBOL_FALLBACK_CSS);
	expect(SYMBOL_FALLBACK_CSS).toContain('data:font/woff2;base64,');
	expect(SYMBOL_FALLBACK_CSS).not.toMatch(/https?:/u);
	withSymbolFallback('"Georgia", serif');
	await symbolFallbackSettled();
	expect(document.querySelectorAll('#ooxml-symbol-fallback')).toHaveLength(1);
});

it('does not duplicate the fallback and works with only a generic family', () => {
	const family = withSymbolFallback('sans-serif');
	expect(family).toBe('"OOXML Noto Symbols", sans-serif');
	expect(withSymbolFallback(family)).toBe(family);
});

it('loads the face data once, on first use', async () => {
	const first = loadSymbolFallbackCss();
	expect(loadSymbolFallbackCss()).toBe(first);
	expect(await first).toBe(SYMBOL_FALLBACK_CSS);
	// Many runs in one render add one rule, once its data is in.
	withSymbolFallback('Arial');
	withSymbolFallback('Calibri');
	await symbolFallbackSettled();
	expect(document.querySelectorAll('#ooxml-symbol-fallback')).toHaveLength(1);
});
