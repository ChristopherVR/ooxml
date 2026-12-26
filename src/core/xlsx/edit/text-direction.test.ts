// The text direction of a cell (`alignment/@readingOrder`) through files, copies and HTML.
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseAddress, parseRange } from '../address';
import { getCell } from '../cells';
import type { Workbook } from '../model';
import { loadOds } from '../ods/read';
import { saveOds } from '../ods/write';
import { loadXlsx } from '../read/index';
import { styleAt } from '../styles';
import { createWorkbook, defaultCellStyle } from '../workbook';
import { saveXlsx } from '../write/index';
import { loadXlsb, saveXlsb } from '../xlsb/index';
import { toHtml } from './clipboard-html';
import { parseHtmlTable } from './clipboard-html-parse';
import { createEditSession } from './session';

const R = (ref: string) => parseRange(ref)!;

/** A1 follows its text, B1 is set left to right and C1 right to left. */
function book(workbook = createWorkbook()) {
	const edit = createEditSession(workbook);
	edit.setRangeValues(0, { row: 0, col: 0 }, [['a', 'b', 'c']]);
	edit.applyStyle(0, [R('B1')], { alignment: { readingOrder: 1, wrapText: true } });
	edit.applyStyle(0, [R('C1')], { alignment: { readingOrder: 2 } });
	return { workbook, edit };
}
const orders = (workbook: Workbook, row = 0) =>
	[0, 1, 2].map(
		(col) =>
			styleAt(workbook, getCell(workbook.sheets[0]!, row, col)?.styleId).alignment?.readingOrder,
	);
const EXPECTED = [undefined, 1, 2];

describe('the text direction of a cell', () => {
	it.each([
		['xlsx', async (wb: Workbook) => loadXlsx(await saveXlsx(wb))],
		['ods', async (wb: Workbook) => loadOds(await saveOds(wb))],
	])('is kept in %s', async (_type, roundTrip) => {
		expect(orders(await roundTrip(book().workbook))).toEqual(EXPECTED);
	});

	it('is kept in xlsb', async () => {
		const file = new URL('../__fixtures__/xlsb/excel-features.xlsb', import.meta.url);
		const { workbook } = book(await loadXlsb(new Uint8Array(readFileSync(file))));
		expect(orders(await loadXlsb(await saveXlsb(workbook)))).toEqual(EXPECTED);
	});

	it('goes along with pasted formats, as one undo step', () => {
		const { workbook, edit } = book();
		edit.setRangeValues(0, { row: 2, col: 0 }, [['x', 'y', 'z']]);
		edit.paste(0, parseAddress('A3')!, edit.copy(0, R('A1:C1')), 'formats');
		expect(orders(workbook, 2)).toEqual(EXPECTED);
		expect(getCell(workbook.sheets[0]!, 2, 2)?.value).toBe('z');
		edit.undo();
		expect(orders(workbook, 2)).toEqual([undefined, undefined, undefined]);
	});

	it('is written to clipboard HTML and read from it', () => {
		const { workbook, edit } = book();
		const html = toHtml(edit.copy(0, R('A1:C1')).cells, workbook.theme);
		expect(html.match(/direction:/g)).toHaveLength(2);
		const { data } = parseHtmlTable(html, defaultCellStyle())!;
		expect(data[0]!.map((cell) => cell?.style?.alignment?.readingOrder)).toEqual(EXPECTED);
	});
});
