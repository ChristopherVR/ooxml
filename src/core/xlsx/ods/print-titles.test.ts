import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { printTitles } from '../layout/print-titles';
import { loadXlsx } from '../read';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write';
import { loadOds } from './read';
import { odsPackage, table } from './test-support';
import { saveOds } from './write';

const tabs = ["April's_Report", 'Second', 'Third'];
const rows = '<table:table-row><table:table-cell/></table:table-row>';
const named = (entry: string) => '<table:named-expressions>' + entry + '</table:named-expressions>';
const native = (address: string) =>
	'<table:named-range table:name="Print_Titles" table:cell-range-address="' + address + '"/>';
const union =
	'<table:named-expression table:name="Print_Titles" table:expression="of:=[Third.$B:.$C]~[Third.$2:.$4]" table:base-cell-address="First.$A$1"/>';
const expected = [
	{ rows: { start: 0, end: 1 } },
	{ columns: { start: 1, end: 3 } },
	{ rows: { start: 1, end: 3 }, columns: { start: 1, end: 2 } },
];
const builtIns = ["'April''s_Report'!$1:$2", 'Second!$B:$D', 'Third!$2:$4,Third!$B:$C'].map(
	(formula, localSheet) => ({ name: '_xlnm.Print_Titles', formula, localSheet }),
);

describe('Excel OpenDocument print titles', () => {
	it('reads native row, column and combined print title ranges and carries them into XLSX', async () => {
		const book = await loadOds(
			await odsPackage({
				body:
					table(rows + named(native("'April''s_Report'.$A$1:'April''s_Report'.$XFD$2")), tabs[0]) +
					table(rows + named(native('Second.$B$1:Second.$D$1048576')), tabs[1]) +
					table(rows + named(union), tabs[2]),
			}),
		);
		expect(book.definedNames).toEqual(builtIns);
		expect(expected.map((_, index) => printTitles(book, index))).toEqual(expected);
		const xlsx = await loadXlsx(await saveXlsx(book));
		expect(expected.map((_, index) => printTitles(xlsx, index))).toEqual(expected);
	});

	it('writes local named ranges for one axis and a union for both axes', async () => {
		const book = createWorkbook({ sheets: tabs });
		book.definedNames = builtIns;
		const bytes = await saveOds(book);
		const xml = await (await JSZip.loadAsync(bytes)).file('content.xml')?.async('string');
		expect(xml).toContain(
			`table:cell-range-address="'April''s_Report'.$A$1:'April''s_Report'.$XFD$2"`,
		);
		expect(xml).toContain('table:cell-range-address="Second.$B$1:Second.$D$1048576"');
		expect(xml).toContain('table:expression="of:=[Third.$B:.$C]~[Third.$2:.$4]"');
		expect(xml).not.toContain('_xlnm.Print_Titles');
		const saved = await loadOds(bytes);
		expect(expected.map((_, index) => printTitles(saved, index))).toEqual(expected);
	});

	it('does not turn global, cross-sheet or ordinary names into sheet print metadata', async () => {
		const book = await loadOds(
			await odsPackage({
				body:
					table(rows + named(native('Other.$A$1:Other.$XFD$4')), 'Own') +
					table(
						rows +
							named(
								'<table:named-expression table:name="Print_Titles" table:expression="of:=42"/>',
							),
						'Other',
					) +
					named(native('Own.$A$1:Own.$XFD$4')),
			}),
		);
		expect(printTitles(book, 0)).toEqual({});
		expect(printTitles(book, 1)).toEqual({});
		expect(book.definedNames).toHaveLength(3);
		expect(book.definedNames.every(({ name }) => name === 'Print_Titles')).toBe(true);
	});

	it('reports unrepresentable or unsupported title definitions on ODS export', async () => {
		const book = createWorkbook({ sheets: ['A', 'B'] });
		book.definedNames = [
			{ name: '_xlnm.Print_Titles', localSheet: 0, formula: 'A!$1:$1048576' },
			{ name: '_xlnm.Print_Titles', localSheet: 1, formula: 'A!$1:$2' },
		];
		const warnings: string[] = [];
		const saved = await loadOds(await saveOds(book, { onLoss: (loss) => warnings.push(...loss) }));
		expect(saved.definedNames).toEqual([]);
		expect(warnings).toContain('Some print title ranges are not saved in .ods.');
	});
});
