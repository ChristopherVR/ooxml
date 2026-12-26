import { describe, expect, it } from 'vitest';
import { putCell } from '../cells';
import { createEditSession } from '../edit/session';
import type { Alignment, CellValue } from '../model';
import { createWorkbook } from '../workbook';
import { cellView } from './cell-view';
import { alignsRight, readsRightToLeft } from './reading-order';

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

describe('the reading order of a cell', () => {
	it('follows the first strong character unless it is set', () => {
		for (const [text, rtl] of [
			[HEBREW, true],
			['abc שלום', false],
			['مرحبا', true],
			[' 12) שלום', true],
			['\u200eשלום', false],
			['123', false],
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

	it('aligns General text to the side it starts at', () => {
		expect(view(HEBREW)).toMatchObject({ hAlign: 'right', rtl: true, overflow: true });
		expect(view(HEBREW, { readingOrder: 1 })).toMatchObject({ hAlign: 'left' });
		expect(view(HEBREW, { readingOrder: 1 })).not.toHaveProperty('rtl');
		expect(view('abc', { readingOrder: 2 })).toMatchObject({ hAlign: 'right', rtl: true });
		expect(view('abc')).toMatchObject({ hAlign: 'left' });
		expect(view('abc')).not.toHaveProperty('rtl');
		// The indent is kept at the side of the text.
		expect(view(HEBREW, { indent: 2 }).indentPx).toBe(view('abc', { indent: 2 }).indentPx);
	});

	it('leaves an alignment that is set', () => {
		for (const horizontal of ['left', 'center', 'right', 'justify', 'fill'] as const)
			expect(view(HEBREW, { horizontal })).toMatchObject({ hAlign: horizontal, rtl: true });
		expect(alignsRight(view(HEBREW, { horizontal: 'justify' }))).toBe(true);
		expect(alignsRight(view('abc', { horizontal: 'justify' }))).toBe(false);
		expect(alignsRight(view(HEBREW, { horizontal: 'left' }))).toBe(false);
	});

	it('keeps numbers, logical values and errors as they are', () => {
		for (const readingOrder of [0, 1, 2]) {
			expect(view(-5, { readingOrder })).toMatchObject({ text: '-5', hAlign: 'right' });
			expect(view(-5, { readingOrder })).not.toHaveProperty('rtl');
			expect(view(true, { readingOrder })).toMatchObject({ hAlign: 'center' });
			expect(view({ error: '#N/A' }, { readingOrder })).toMatchObject({ hAlign: 'center' });
		}
		// A format with right-to-left words is read by them.
		expect(view(5, {}, '"סך" 0')).toMatchObject({ hAlign: 'right', rtl: true, isNumber: true });
	});
});
