// Excel leaves out the blank pages that end a sheet's print order, and keeps a blank page between
// two printed ones. Page counts are those of Excel's native PDF export of the same packages.
import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { createEditSession, type EditSession } from '../edit';
import { loadXlsx } from '../read';
import { createWorkbook } from '../workbook';
import { HEAD, X, miniPackage, ws } from '../write/mini-package-fixtures';
import { exportXlsxPdf } from './index';

/** Styles: 0 plain, 1 thin borders, 2 a date number format only. */
const STYLES =
	`${HEAD}<styleSheet xmlns="${X}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
	'<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
	'<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>' +
	'<border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/><diagonal/></border></borders>' +
	'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3">' +
	'<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
	'<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>' +
	'<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>' +
	'<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

const text = (ref: string) => `<c r="${ref}" t="inlineStr"><is><t>${ref}</t></is></c>`;

interface Layout {
	/** Rows 1 to `filled` hold text in columns A to E. */
	filled?: number;
	/** Rows 1 to `side` hold text in columns G to J. */
	side?: number;
	/** Rows whose column K holds text. */
	last?: readonly number[];
	/** A cell written into row 150. */
	end?: string;
	pageOrder?: string;
	/** Print A1:K150 as the sheet's print area. */
	printArea?: boolean;
	/** Print title rows or columns (zero-based). */
	titles?: Parameters<EditSession['setPrintTitles']>[1];
}

/**
 * 150 rows; columns A to E fill a portrait A4 page across, F to J the next one, K the last one,
 * so a sheet paginates as three columns of three pages.
 */
async function pages({
	filled = 150,
	side = 4,
	last = [],
	end,
	pageOrder,
	printArea,
	titles,
}: Layout) {
	const rows: string[] = [];
	for (let r = 1; r <= 150; r++) {
		let cells = '';
		if (r <= filled) cells += ['A', 'B', 'C', 'D', 'E'].map((c) => text(`${c}${r}`)).join('');
		if (r <= side) cells += ['G', 'H', 'I', 'J'].map((c) => text(`${c}${r}`)).join('');
		if (last.includes(r)) cells += text(`K${r}`);
		if (r === 150 && end) cells += end;
		if (cells) rows.push(`<row r="${r}">${cells}</row>`);
	}
	const xml = ws(
		rows.join(''),
		'<cols><col min="1" max="11" width="16" customWidth="1"/></cols>',
		'<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
			`<pageSetup paperSize="9" orientation="portrait"${pageOrder ? ` pageOrder="${pageOrder}"` : ''}/>`,
	);
	const workbook = await loadXlsx(
		await miniPackage({ sheets: [{ name: 'Sheet1', xml }], styles: STYLES }),
	);
	if (titles) createEditSession(workbook).setPrintTitles(0, titles);
	if (printArea)
		workbook.sheets[0]!.pageSetup = {
			...workbook.sheets[0]!.pageSetup,
			printArea: { start: { row: 0, col: 0 }, end: { row: 149, col: 10 } },
		};
	return (await exportXlsxPdf(workbook)).report.pages;
}

const range = (from: number, to: number) =>
	Array.from({ length: to - from + 1 }, (_, i) => from + i);

it('prints numbered column headings in R1C1 style', async () => {
	const workbook = createWorkbook();
	const session = createEditSession(workbook);
	session.setCellValue(0, 0, 1, 'Total');
	workbook.sheets[0]!.printOptions = { headings: true };
	session.setReferenceStyle('R1C1');
	const { bytes } = await exportXlsxPdf(workbook);
	const { spans } = await (await openPdf(bytes)).page(0);
	expect(spans.map(({ text }) => text)).toEqual(['1', '2', '1', 'Total']);
});

describe('blank pages at the end of a sheet', () => {
	it('leaves out the blank pages that end the print order', async () => {
		expect(await pages({ last: range(1, 4) })).toBe(7);
		expect(await pages({ last: range(1, 4), pageOrder: 'overThenDown' })).toBe(7);
	});

	it('keeps a blank page between printed pages', async () => {
		expect(await pages({ last: [...range(1, 4), ...range(140, 150)] })).toBe(9);
		expect(await pages({ filled: 50, side: 0, last: range(1, 150) })).toBe(9);
	});

	it('prints every page of a print area', async () => {
		expect(await pages({ last: range(1, 4), printArea: true })).toBe(9);
	});

	it('prints every page of a sheet with print titles', async () => {
		// Excel 16 prints every page, blank ones included: twelve with title row 1, which leaves
		// room for one row fewer a page, and nine with title column A or K.
		const one = { start: 0, end: 0 };
		expect(await pages({ last: range(1, 4), titles: { rows: one } })).toBe(12);
		expect(await pages({ last: range(1, 4), titles: { columns: one } })).toBe(9);
		expect(await pages({ last: range(1, 4), titles: { columns: { start: 10, end: 10 } } })).toBe(9);
	});

	it('prints a last page that holds only a border, not one with only a number format', async () => {
		expect(await pages({ last: range(1, 4), end: '<c r="K150" s="1"/>' })).toBe(9);
		expect(await pages({ last: range(1, 4), end: '<c r="K150" s="2"/>' })).toBe(7);
	});
});

/**
 * A1:H3 in eight 20-character columns, two portrait A4 pages across, and one more value in row
 * 200: in column I, hidden or not, or in column H of a hidden row.
 */
async function pagesWithFarValue(place: 'hidden column' | 'hidden row' | 'visible column') {
	const top = range(1, 3)
		.map((r) => `<row r="${r}">${[...'ABCDEFGH'].map((c) => text(`${c}${r}`)).join('')}</row>`)
		.join('');
	const far =
		place === 'hidden row'
			? `<row r="200" hidden="1">${text('H200')}</row>`
			: `<row r="200">${text('I200')}</row>`;
	const hidden =
		place === 'hidden column' ? '<col min="9" max="9" width="9" hidden="1" customWidth="1"/>' : '';
	const xml = ws(
		top + far,
		`<cols><col min="1" max="8" width="20" customWidth="1"/>${hidden}</cols>`,
		'<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
			'<pageSetup paperSize="9" orientation="portrait"/>',
	);
	const workbook = await loadXlsx(
		await miniPackage({ sheets: [{ name: 'Sheet1', xml }], styles: STYLES }),
	);
	return (await exportXlsxPdf(workbook)).report.pages;
}

/** The text of a sheet with `start` in A1 and `merged label` in a merge whose anchor is hidden. */
async function textWithHiddenAnchor(merge: 'B2:C2' | 'B2:B3') {
	const hiddenColumn = merge === 'B2:C2';
	const xml = ws(
		`<row r="1">${text('A1').replace('>A1<', '>start<')}</row>` +
			`<row r="2"${hiddenColumn ? '' : ' hidden="1"'}>` +
			`${text('B2').replace('>B2<', '>merged label<')}</row><row r="3"/>`,
		hiddenColumn ? '<cols><col min="2" max="2" width="9" hidden="1" customWidth="1"/></cols>' : '',
		'<mergeCells count="1">' +
			`<mergeCell ref="${merge}"/></mergeCells>` +
			'<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
			'<pageSetup paperSize="9" orientation="portrait"/>',
	);
	const workbook = await loadXlsx(
		await miniPackage({ sheets: [{ name: 'Sheet1', xml }], styles: STYLES }),
	);
	const pdf = await openPdf((await exportXlsxPdf(workbook)).bytes);
	return (await pdf.page(0)).spans.map((span) => span.text).join(' ');
}

describe('the printed range of a sheet without a print area', () => {
	it('leaves out the cells of hidden columns and rows', async () => {
		expect(await pagesWithFarValue('hidden column')).toBe(2);
		expect(await pagesWithFarValue('hidden row')).toBe(2);
		expect(await pagesWithFarValue('visible column')).toBe(12);
	});

	it('keeps a merge whose anchor is hidden and whose other cells are not', async () => {
		// Excel prints the label in the visible part of the merge, C2 or B3.
		expect(await textWithHiddenAnchor('B2:C2')).toContain('merged label');
		expect(await textWithHiddenAnchor('B2:B3')).toContain('merged label');
	});

	it('keeps the last page that only the visible part of such a merge reaches', async () => {
		// `start` in A1, `label` in B5:B6 with row 5 hidden, manual breaks before rows 3 and 5:
		// Excel prints three pages, the second blank and the label alone on the last.
		const xml = ws(
			`<row r="1">${text('A1').replace('>A1<', '>start<')}</row>` +
				`<row r="5" hidden="1">${text('B5').replace('>B5<', '>label<')}</row><row r="6"/>`,
			'',
			'<mergeCells count="1"><mergeCell ref="B5:B6"/></mergeCells>' +
				'<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
				'<pageSetup paperSize="9" orientation="portrait"/>' +
				'<rowBreaks count="2" manualBreakCount="2"><brk id="2" max="16383" man="1"/>' +
				'<brk id="4" max="16383" man="1"/></rowBreaks>',
		);
		const workbook = await loadXlsx(
			await miniPackage({ sheets: [{ name: 'Sheet1', xml }], styles: STYLES }),
		);
		const { bytes, report } = await exportXlsxPdf(workbook);
		expect(report.pages).toBe(3);
		const pdf = await openPdf(bytes);
		expect((await pdf.page(2)).spans.map((span) => span.text).join(' ')).toBe('label');
	});

	it.each([
		// Excel's PDF of `start` in A1 and `label` in B5:B20 with breaks before rows 3, 6, 10 and 15:
		// five pages, with row 5 hidden the label on the third aligned to the top, on the fourth
		// centred and on the fifth aligned to the bottom; with row 5 shown, aligned to the top, on the
		// second.
		{ hidden: true, vertical: 'top', page: 2 },
		{ hidden: true, vertical: 'center', page: 3 },
		{ hidden: true, vertical: 'bottom', page: 4 },
		{ hidden: false, vertical: 'top', page: 1 },
	])(
		'prints the text of a merge across pages once, at its aligned place (%j)',
		async ({ hidden, vertical, page }) => {
			const styles = STYLES.replace('<cellXfs count="3">', '<cellXfs count="4">').replace(
				'</cellXfs>',
				`<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="${vertical}"/></xf></cellXfs>`,
			);
			const xml = ws(
				`<row r="1">${text('A1').replace('>A1<', '>start<')}</row>` +
					`<row r="5"${hidden ? ' hidden="1"' : ''}>` +
					`${text('B5').replace('>B5<', '>label<').replace('<c r="B5"', '<c r="B5" s="3"')}</row>`,
				'',
				'<mergeCells count="1"><mergeCell ref="B5:B20"/></mergeCells>' +
					'<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
					'<pageSetup paperSize="9" orientation="portrait"/>' +
					'<rowBreaks count="4" manualBreakCount="4"><brk id="2" max="16383" man="1"/>' +
					'<brk id="5" max="16383" man="1"/><brk id="9" max="16383" man="1"/>' +
					'<brk id="14" max="16383" man="1"/></rowBreaks>',
			);
			const workbook = await loadXlsx(
				await miniPackage({ sheets: [{ name: 'Sheet1', xml }], styles }),
			);
			const pdf = await openPdf((await exportXlsxPdf(workbook)).bytes);
			const texts: string[] = [];
			for (let index = 0; index < pdf.pageCount; index++)
				texts.push((await pdf.page(index)).spans.map((span) => span.text).join(' '));
			expect(texts).toEqual(['start', '', '', '', ''].map((t, i) => (i === page ? 'label' : t)));
		},
	);
});
