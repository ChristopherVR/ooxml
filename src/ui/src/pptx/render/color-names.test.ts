import type { PptxThemeColorScheme } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { parseDrawingColor } from './drawing-color';
import { applyStyleText, resolveStyleFillColor } from './table-style-fill';
import { tableSchemeColor } from './table-style-scheme';

// A scheme or preset colour name read from the file is looked up in a table
// of real colours; a name that is only a member of Object.prototype is an unknown name.
const NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];
const scheme = { dk1: '#000000', lt1: '#FFFFFF' } as unknown as PptxThemeColorScheme;

describe('table style scheme colour names', () => {
	it('still resolves real keys and the default clrMap aliases', () => {
		expect(tableSchemeColor(scheme, 'dk1')).toBe('#000000');
		expect(tableSchemeColor(scheme, 'tx1')).toBe('#000000');
		expect(tableSchemeColor(scheme, 'bg1')).toBe('#FFFFFF');
	});

	for (const name of NAMES) {
		it(`reads ${name} like an unknown key`, () => {
			expect(tableSchemeColor(scheme, name)).toBeUndefined();
			expect(resolveStyleFillColor({ schemeColor: name } as never, scheme)).toBe(
				resolveStyleFillColor({ schemeColor: 'notAKey' } as never, scheme),
			);
			const css = {} as Record<string, unknown>;
			applyStyleText({ fontSchemeColor: name } as never, scheme, css as never);
			const unknown = {} as Record<string, unknown>;
			applyStyleText({ fontSchemeColor: 'notAKey' } as never, scheme, unknown as never);
			expect(css).toEqual(unknown);
		});
	}
});

describe('drawing colour names', () => {
	for (const name of ['constructor', '__proto__', 'Constructor', '__PROTO__']) {
		it(`reads ${name} as an unknown preset and scheme name`, () => {
			expect(parseDrawingColor({ 'a:prstClr': { '@_val': name } } as never)).toBeUndefined();
			expect(parseDrawingColor({ 'a:schemeClr': { '@_val': name } } as never)).toBeUndefined();
			expect(
				parseDrawingColor({ 'a:schemeClr': { '@_val': name } } as never, { accent1: '#112233' }),
			).toBeUndefined();
		});
	}
});
