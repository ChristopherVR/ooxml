import { describe, expect, it } from 'vitest';
import { putCell } from '../cells';
import { createEditSession } from '../edit/session';
import type { Alignment, CellValue } from '../model';
import { createWorkbook } from '../workbook';
import { cellView } from './cell-view';
import { alignsRight, lastLineSide, readsRightToLeft } from './reading-order';

const HEBREW = 'שלום abc';

function view(value: CellValue, alignment: Alignment = {}, numFmt?: string) {
	const workbook = createWorkbook();
	putCell(workbook.sheets[0]!, 0, 0, { value });
	const at = { row: 0, col: 0 };
	createEditSession(workbook).applyStyle(0, [{ start: at, end: at }], {
		alignment,
		...(numFmt && { numFmt }),
	});
	return cellView(workbook, 0, 0, 0);
}

// Measured with Excel 16: cells with these texts and settings exported to PDF, and the place and
// order of their characters read back. Sheets of both directions gave the same.
describe('the reading order of a cell', () => {
	it('follows the first character that is no space unless it is set', () => {
		for (const [text, rtl] of [
			[HEBREW, true],
			['abc שלום', false],
			['مرحبا', true],
			['  שלום', true],
			['\nשלום', true],
			['\u200fabc', true],
			['\u202babc', true],
			['\u200eשלום', false],
			// Nothing else is passed over, neither tabs nor signs nor digits.
			['\tשלום', false],
			['\u00a0שלום', false],
			['12 שלום', false],
			['٣ مرحبا', false],
			['(שלום', false],
			['•שלום', false],
			['123', false],
			['  ', false],
			['', false],
		] as const) {
			expect(readsRightToLeft(text), text).toBe(rtl);
			expect(readsRightToLeft(text, 0), text).toBe(rtl);
			expect(readsRightToLeft(text, 1), text).toBe(false);
			expect(readsRightToLeft(text, 2), text).toBe(true);
			// Not a value of the format: read as Context.
			expect(readsRightToLeft(text, 7), text).toBe(rtl);
		}
	});

	it('puts General text at the side of its first letter, whatever its reading order', () => {
		for (const [text, hAlign] of [
			[HEBREW, 'right'],
			['שa', 'right'],
			['  שלום', 'right'],
			['\tשלום', 'right'],
			['123 שלום', 'right'],
			['1:2 שלום', 'right'],
			['٣ مرحبا', 'right'],
			['[שלום', 'right'],
			['?שלום', 'right'],
			['•שלום', 'right'],
			['–שלום', 'right'],
			['₪שלום', 'right'],
			['\u2067שלום\u2069', 'right'],
			['\u200fabc', 'right'],
			['\u202eabc', 'right'],
			// These signs count as left to right, as does all outside the first plane.
			['(שלום', 'left'],
			['...שלום', 'left'],
			['-שלום', 'left'],
			['$שלום', 'left'],
			['"שלום"', 'left'],
			['1.5 שלום', 'left'],
			['₽שלום', 'left'],
			['😀שלום', 'left'],
			['\u200eשלום', 'left'],
			['\u202aשלום', 'left'],
			['abc שלום', 'left'],
			['abc', 'left'],
			['(123)', 'left'],
			['٣٤٥', 'left'],
		] as const)
			for (const readingOrder of [0, 1, 2])
				expect(view(text, { readingOrder }).hAlign, `${text} ${readingOrder}`).toBe(hAlign);
		expect(view(HEBREW)).toMatchObject({ rtl: true, overflow: true });
		expect(view(HEBREW, { readingOrder: 1 })).not.toHaveProperty('rtl');
		expect(view('abc', { readingOrder: 2 })).toMatchObject({ rtl: true });
		expect(view('123 שלום')).not.toHaveProperty('rtl');
		expect(view(HEBREW, { indent: 2 }).indentPx).toBe(view('abc', { indent: 2 }).indentPx);
	});

	it('leaves an alignment that is set', () => {
		for (const horizontal of ['left', 'center', 'right', 'justify', 'fill'] as const)
			expect(view(HEBREW, { horizontal })).toMatchObject({ hAlign: horizontal, rtl: true });
		expect(alignsRight(view(HEBREW, { horizontal: 'left' }))).toBe(false);
	});

	it('spreads text from the side Excel does', () => {
		const at = (text: string, horizontal: Alignment['horizontal']) =>
			[0, 1, 2].map((readingOrder) =>
				alignsRight(view(text, { horizontal: horizontal!, readingOrder })) ? 'right' : 'left',
			);
		for (const horizontal of ['justify', 'distributed'] as const) {
			expect(at(HEBREW, horizontal)).toEqual(['right', 'right', 'right']);
			expect(at('abc', horizontal)).toEqual(['left', 'left', 'left']);
			expect(at('1 שלום', horizontal)).toEqual(['left', 'left', 'left']);
		}
		expect(at(HEBREW, 'fill')).toEqual(['right', 'left', 'right']);
		expect(at('abc', 'fill')).toEqual(['left', 'left', 'right']);
		expect(at('1 שלום', 'fill')).toEqual(['right', 'left', 'right']);
		// Its last line needs saying where the direction starts at the other side.
		expect(lastLineSide(view('abc', { horizontal: 'justify', readingOrder: 2 }))).toBe('left');
		expect(lastLineSide(view(HEBREW, { horizontal: 'justify', readingOrder: 1 }))).toBe('right');
		expect(lastLineSide(view(HEBREW, { horizontal: 'justify' }))).toBeUndefined();
	});

	it('reorders numbers and errors that are set right to left, in their place', () => {
		for (const readingOrder of [0, 1, 2]) {
			const rtl = readingOrder === 2 ? true : undefined;
			for (const [value, hAlign] of [
				[-5, 'right'],
				[true, 'center'],
				[{ error: '#N/A' }, 'center'],
			] as const) {
				const shown = view(value, { readingOrder });
				expect(shown.hAlign).toBe(hAlign);
				expect(shown.rtl).toBe(rtl);
			}
		}
		// A format with right-to-left words is read by its first character.
		expect(view(5, {}, '"סך" 0')).toMatchObject({ hAlign: 'right', rtl: true, isNumber: true });
		expect(view(7, {}, '0 "שלום"')).toMatchObject({ hAlign: 'right' });
		expect(view(7, {}, '0 "שלום"')).not.toHaveProperty('rtl');
	});

	it('reads the longest texts in one pass', () => {
		const started = performance.now();
		for (const text of [
			`${' '.repeat(32_766)}ש`,
			`${'\u2067'.repeat(32_766)}ש`,
			`${'1'.repeat(32_766)}ש`,
		])
			expect(view(text).hAlign).toBe('right');
		expect(performance.now() - started).toBeLessThan(2000);
	});
});
