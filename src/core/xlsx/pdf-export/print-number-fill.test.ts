// Excel repeats the fill character of a number format (`*x`) across the printed cell, whatever
// the cell's alignment: the currency symbol of an accounting format sits at the left edge of the
// cell and the number at the right edge, as in Excel's native PDF export.
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { parseRange } from '../address';
import { createEditSession } from '../edit/session';
import type { HorizontalAlignment } from '../model';
import { createWorkbook } from '../workbook';
import { exportXlsxPdf } from './index';

/** The spans of A1 holding `value` under `numFmt`, in a column 30 characters wide. */
async function printed(value: number, numFmt: string, horizontal?: HorizontalAlignment) {
	const book = createWorkbook();
	const edit = createEditSession(book);
	edit.setCellValue(0, 0, 0, value);
	const a1 = [parseRange('A1')!];
	edit.applyStyle(0, a1, { numFmt });
	if (horizontal) edit.applyStyle(0, a1, { alignment: { horizontal } });
	edit.setColumnWidth(0, [0], 30);
	const { bytes } = await exportXlsxPdf(book, { now: new Date(0) });
	return (await openPdf(bytes)).page(0).then((page) => page.spans);
}

describe('number formats with a fill character', () => {
	it('repeats the fill character across the cell', async () => {
		const spans = await printed(8, '0*-');
		expect(spans.map(({ text }) => text).join('')).toMatch(/^8-{20,}$/u);
	});

	it('puts the symbol at the left edge and the number at the right edge, whatever the alignment', async () => {
		for (const horizontal of [undefined, 'left', 'center', 'right'] as const) {
			const spans = await printed(8.89, '"$"* #,##0.00', horizontal);
			const text = spans.map(({ text }) => text).join('');
			expect(text).toMatch(/^\$ {20,}8\.89$/u);
			const first = spans[0]!;
			const last = spans.at(-1)!;
			// A column of 30 characters is about 160 points wide.
			expect(last.x + last.width - first.x).toBeGreaterThan(140);
		}
	});
});
