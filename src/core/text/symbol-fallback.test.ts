import { describe, expect, it } from 'vitest';

import { withSymbolFallbackFamily } from './font-substitution';
import { symbolMarkerFallback, symbolTextFallback } from './symbol-fallback';

describe('symbol fallback', () => {
	it('puts the bundled face after the authored faces and before a generic, once', () => {
		expect(withSymbolFallbackFamily('"Georgia", serif')).toBe(
			'"Georgia", "OOXML Noto Symbols", serif',
		);
		expect(withSymbolFallbackFamily('Georgia')).toBe('Georgia, "OOXML Noto Symbols"');
		const generic = withSymbolFallbackFamily('sans-serif');
		expect(generic).toBe('"OOXML Noto Symbols", sans-serif');
		expect(withSymbolFallbackFamily(generic)).toBe(generic);
	});

	it('translates a symbol marker unless the font paints it or it is already Unicode', () => {
		expect(symbolMarkerFallback('Wingdings', '§ ')).toBe('▪ ');
		expect(symbolMarkerFallback('Wingdings', '\u007f')).toBe('•');
		expect(symbolMarkerFallback('Wingdings', '✔')).toBe('✔');
		expect(symbolMarkerFallback('Wingdings', '§', () => true)).toBeUndefined();
		expect(symbolMarkerFallback('Wingdings', ' ')).toBeUndefined();
		expect(symbolMarkerFallback('Arial', '§')).toBeUndefined();
		expect(symbolMarkerFallback(undefined, '§')).toBeUndefined();
	});

	it('translates the run glyphs the font does not paint and keeps the UTF-16 length', () => {
		expect(symbolTextFallback('Symbol', 'a b')).toBe('α β');
		expect(symbolTextFallback('Symbol', 'ab', (_, char) => char === 'a')).toBe('aβ');
		expect(symbolTextFallback('Calibri', 'ab')).toBeUndefined();
		expect(symbolTextFallback('Symbol', '')).toBeUndefined();
	});
});
