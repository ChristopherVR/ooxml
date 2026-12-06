import { expect, it } from 'vitest';
import { createWorkbook } from '../workbook';
import { createEditSession } from '../edit/session';
import { parseRange } from '../address';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { paginateWorksheet, printRange } from './print-layout';
import { sheetPageBreaks } from './print-breaks';

const setup = () => {
	const wb = createWorkbook();
	const edit = createEditSession(wb);
	for (let r = 0; r < 10; r++) for (let c = 0; c < 4; c++) edit.setCellInput(0, r, c, `${r}:${c}`);
	return { wb, edit };
};

it('extends the implicit print range for painted blanks and formulas', () => {
	const wb = createWorkbook();
	const edit = createEditSession(wb);
	edit.setCellValue(0, 0, 0, 'Anchor');
	const far = parseRange('AM1')!;
	edit.applyStyle(0, [far], { font: { bold: true }, numFmt: '0.00' });
	expect(printRange(wb, 0)).toEqual(parseRange('A1'));
	edit.applyStyle(0, [far], { border: { left: { style: 'thin' } } });
	expect(printRange(wb, 0)).toEqual(parseRange('A1:AM1'));
	edit.setCellInput(0, 0, 40, '=""');
	expect(printRange(wb, 0)).toEqual(parseRange('A1:AO1'));
});

it('keeps the leading pages before a distant cell in an implicit print area', () => {
	const wb = createWorkbook();
	const edit = createEditSession(wb);
	edit.setCellValue(0, 0, 25, 'Z1');
	expect(printRange(wb, 0)).toEqual(parseRange('A1:Z1'));
	const pages = paginateWorksheet(wb, 0).pages;
	expect(pages).toHaveLength(3);
	expect(pages.at(-1)?.columns).toContain(25);

	edit.setPageSetup(0, { printArea: parseRange('Z1')! });
	expect(paginateWorksheet(wb, 0).pages).toHaveLength(1);
});

it('paginates manual row/column breaks in native down-then-over and over-then-down order', async () => {
	const { wb, edit } = setup();
	edit.setPageBreak(0, 'row', 5);
	edit.setPageBreak(0, 'col', 2);
	const layout = paginateWorksheet(wb, 0);
	expect(layout.pages.map((page) => page.range)).toEqual(
		['A1:B5', 'A6:B10', 'C1:D5', 'C6:D10'].map((ref) => parseRange(ref)),
	);
	edit.setPageSetup(0, {
		pageOrder: 'overThenDown',
		paperSize: 9,
		orientation: 'landscape',
		scale: 75,
	});
	expect(paginateWorksheet(wb, 0).pages.map((page) => page.range)).toEqual(
		['A1:B5', 'C1:D5', 'A6:B10', 'C6:D10'].map((ref) => parseRange(ref)),
	);
	const loaded = await loadXlsx(await saveXlsx(wb));
	expect(loaded.sheets[0]!.pageSetup).toMatchObject({
		pageOrder: 'overThenDown',
		paperSize: 9,
		orientation: 'landscape',
		scale: 75,
	});
	expect(sheetPageBreaks(loaded.sheets[0]!, 'row')[0]).toMatchObject({ before: 5, manual: true });
	expect(paginateWorksheet(loaded, 0).pages).toHaveLength(4);
});

it('fits complete rows and columns, ignores manual breaks, and handles hidden dimensions', () => {
	const { wb, edit } = setup();
	const sheet = wb.sheets[0]!;
	sheet.columns = [{ min: 0, max: 3, width: 65 }];
	edit.setPageBreak(0, 'col', 1);
	edit.setPageSetup(0, { fitToWidth: 2, fitToHeight: 0 });
	const layout = paginateWorksheet(wb, 0);
	expect(layout.pages).toHaveLength(2);
	expect(layout.scale).toBeLessThan(1);
	expect(layout.warnings).toContain('Fit to pages ignores manual page breaks.');
	sheet.columns[0]!.hidden = true;
	expect(paginateWorksheet(wb, 0).pages).toEqual([]);
});

it('fits Calc pages at the largest whole percent that fits', () => {
	const { wb, edit } = setup();
	wb.sheets[0]!.columns = [{ min: 0, max: 3, width: 65 }];
	edit.setPageSetup(0, { fitToWidth: 2, fitToHeight: 0 });
	const continuous = paginateWorksheet(wb, 0);
	const calc = paginateWorksheet(wb, 0, undefined, { wholeScalePercent: true });
	expect(calc.scale).toBe(Math.floor(continuous.scale * 100) / 100);
	expect(calc.pages.map((page) => page.range)).toEqual(continuous.pages.map((page) => page.range));
});

it('breaks the whole page at a manual break that spans only some columns, as Excel prints it', async () => {
	const { wb, edit } = setup();
	edit.setPageSetup(0, { printArea: parseRange('A1:B4')! });
	wb.sheets[0]!.preserved.set('rowBreaks', [
		'<rowBreaks xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" manualBreakCount="1"><brk id="2" max="1" man="1"/></rowBreaks>',
	]);
	const read = await loadXlsx(await saveXlsx(wb));
	const layout = paginateWorksheet(read, 0);
	expect(layout.pages.map((page) => page.range)).toEqual(['A1:B2', 'A3:B4'].map(parseRange));
	expect(layout.warnings).toEqual([]);

	// Excel 16 prints A1:C4 on two pages too: the break lists columns A and B only.
	createEditSession(read).setPageSetup(0, { printArea: parseRange('A1:C4')! });
	const wider = paginateWorksheet(read, 0);
	expect(wider.pages.map((page) => page.range)).toEqual(['A1:C2', 'A3:C4'].map(parseRange));
	expect(wider.warnings).toEqual([]);

	// So does the used range A1:D10 without a print area.
	delete read.sheets[0]!.pageSetup!.printArea;
	expect(paginateWorksheet(read, 0).pages.map((page) => page.range)).toEqual(
		['A1:D2', 'A3:D10'].map(parseRange),
	);
});

it('leaves out a manual break whose columns miss the print area, as Excel prints it', async () => {
	// Excel 16 prints F1:H8 on one page with a break after row 4 listing columns A and B, and on
	// two pages when it lists columns F and G.
	const wb = createWorkbook();
	const edit = createEditSession(wb);
	for (let r = 0; r < 8; r++) for (let c = 0; c < 8; c++) edit.setCellInput(0, r, c, `${r}:${c}`);
	edit.setPageSetup(0, { printArea: parseRange('F1:H8')! });
	const withBreak = async (min: number, max: number) => {
		wb.sheets[0]!.preserved.set('rowBreaks', [
			`<rowBreaks xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" manualBreakCount="1"><brk id="4" min="${min}" max="${max}" man="1"/></rowBreaks>`,
		]);
		return paginateWorksheet(await loadXlsx(await saveXlsx(wb)), 0).pages.map((page) => page.range);
	};
	expect(await withBreak(0, 1)).toEqual([parseRange('F1:H8')]);
	expect(await withBreak(5, 6)).toEqual(['F1:H4', 'F5:H8'].map(parseRange));
});

it('keeps manual breaks in the automatic dimension of Fit to Pages', () => {
	const { wb, edit } = setup();
	edit.setPageSetup(0, { fitToWidth: 1, fitToHeight: 0 });
	edit.setPageBreak(0, 'row', 5);
	edit.setPageBreak(0, 'col', 2);
	expect(paginateWorksheet(wb, 0).pages.map((page) => page.range)).toEqual(
		['A1:D5', 'A6:D10'].map(parseRange),
	);

	edit.setPageSetup(0, { fitToWidth: 0, fitToHeight: 1 });
	expect(paginateWorksheet(wb, 0).pages.map((page) => page.range)).toEqual(
		['A1:B10', 'C1:D10'].map(parseRange),
	);
});

it('restores authored and reset breaks with undo and keeps unknown XML and automatic breaks', () => {
	const { wb, edit } = setup();
	const sheet = wb.sheets[0]!;
	sheet.preserved.set('rowBreaks', [
		'<rowBreaks xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" vendor="keep"><brk id="3" max="16383"/><brk id="5" max="16383" man="1" vendor="keep"/></rowBreaks>',
	]);
	edit.setPageBreak(0, 'row', 5);
	expect(sheet.preserved.get('rowBreaks')?.[0]).toContain('vendor="keep"');
	edit.resetPageBreaks(0);
	expect(sheetPageBreaks(sheet, 'row')).toEqual([{ before: 3, min: 0, max: 16383, manual: false }]);
	edit.undo();
	expect(sheetPageBreaks(sheet, 'row')).toHaveLength(2);
	edit.setPageBreak(0, 'row', 5, false);
	expect(sheetPageBreaks(sheet, 'row')).toHaveLength(1);
	edit.undo();
	edit.insertRows(0, 0, 2);
	expect(sheetPageBreaks(sheet, 'row').map((entry) => entry.before)).toEqual([5, 7]);
	expect(() => edit.setPageBreak(0, 'row', 0)).toThrow('after the first');
});

it('rejects impossible margins and bounds preview work', () => {
	const { wb, edit } = setup();
	edit.setPageSetup(0, {
		margins: { left: 10, right: 10, top: 0, bottom: 0, header: 0, footer: 0 },
	});
	expect(() => paginateWorksheet(wb, 0)).toThrow('Margins');
	edit.undo();
	edit.setPageSetup(0, { printArea: parseRange('A1:XFD1048576')! });
	expect(() => paginateWorksheet(wb, 0)).toThrow('one million');
});
