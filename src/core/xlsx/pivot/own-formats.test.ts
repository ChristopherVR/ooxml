// Reports with formats, conditional formats and texts for errors and empty cells. The workbooks are
// Excel's own (generate-excel-pivot-calculated.ps1) with the markup of ECMA-376 Part 1, 18.10 added,
// because no workbook here was saved by Excel with these options on.
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { formatRange, parseRange } from '../address';
import { getCell } from '../cells';
import { createEditSession } from '../edit/session';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { styleAt } from '../styles';
import { pivotGrid } from './aggregate';
import { pivotShareable, pivotUnsharedReason } from './share-limit';

const TABLE = 'xl/pivotTables/pivotTable1.xml';
const STYLES = 'xl/styles.xml';
const SHEET = 'xl/worksheets/sheet1.xml';

type Edits = Record<string, (xml: string) => string>;
async function fixture(name: string, edits: Edits): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(
		readFileSync(new URL(`../__fixtures__/excel-pivot-${name}.xlsx`, import.meta.url)),
	);
	for (const [part, edit] of Object.entries(edits)) {
		const before = await zip.file(part)!.async('string');
		const after = edit(before);
		expect(after, part).not.toBe(before);
		zip.file(part, after);
	}
	return zip.generateAsync({ type: 'uint8array' });
}
const partOf = async (bytes: Uint8Array, part: string) =>
	(await JSZip.loadAsync(bytes)).file(part)!.async('string');
const block = (xml: string, name: string) => new RegExp(`<${name}[ >].*?</${name}>`).exec(xml)?.[0];
const report = (wb: Workbook) => wb.sheets[0]!.pivotTables![0]!;
const valueAt = (wb: Workbook, ref: string) => {
	const { row, col } = at(ref);
	return getCell(wb.sheets[0]!, row, col)?.value ?? null;
};
const at = (ref: string) => ({ row: Number(ref.slice(1)) - 1, col: ref.charCodeAt(0) - 65 });
const boldAt = (wb: Workbook, ref: string) => {
	const { row, col } = at(ref);
	return styleAt(wb, getCell(wb.sheets[0]!, row, col)?.styleId).font?.bold === true;
};
const option = (text: string) => (xml: string) =>
	xml.replace(' dataCaption="Values"', ` dataCaption="Values" ${text}`);

/** calc-item is A3:E8: Fruit, Nuts and Veg by East, West and the calculated Both. */
const FORMATS =
	'<formats count="3">' +
	// The Nuts row (item 1 of Category), the West column (item 1 of Region) and the Category button.
	'<format dxfId="0"><pivotArea collapsedLevelsAreSubtotals="1" fieldPosition="0"><references count="1"><reference field="0" count="1"><x v="1"/></reference></references></pivotArea></format>' +
	'<format dxfId="1"><pivotArea outline="0" cacheIndex="1" fieldPosition="0"><references count="2"><reference field="4294967294" count="1" selected="0"><x v="0"/></reference><reference field="1" count="1" selected="0"><x v="1"/></reference></references></pivotArea></format>' +
	'<format dxfId="0"><pivotArea field="0" type="button" dataOnly="0" labelOnly="1" outline="0" axis="axisRow" fieldPosition="0"/></format>' +
	'</formats>';
const styles = (xml: string) =>
	xml
		.replace(
			'<dxfs count="0"/>',
			'<dxfs count="2"><dxf><font><b/></font></dxf><dxf><font><i/></font></dxf></dxfs>',
		)
		.replace(
			/<fonts count="1"([^>]*)>(<font>)(.*?)<\/fonts>/,
			'<fonts count="2"$1>$2$3$2<b/>$3</fonts>',
		)
		.replace('<cellXfs count="3">', '<cellXfs count="4">')
		.replace(
			'</cellXfs>',
			'<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>',
		);
/** Row 6 (Nuts) is bold in every value cell, as the first format says. */
const boldNuts = (xml: string) => xml.replace(/(<c r="[B-E]6" s=)"2"/g, '$1"3"');
const withFormats = (extra: Edits = {}) =>
	fixture('calc-item', {
		[TABLE]: (xml) => xml.replace('<pivotTableStyleInfo', `${FORMATS}<pivotTableStyleInfo`),
		[STYLES]: styles,
		[SHEET]: boldNuts,
		...extra,
	});
const dataSheet = (wb: Workbook) => wb.sheets.findIndex((sheet) => sheet.name === 'Data');

describe('texts for errors and empty cells', () => {
	const shared = (cell: string, text: string) => (xml: string) =>
		xml.replace(new RegExp(`<c r="${cell}"([^>]*?)(?: t="e")?(?:/>|>.*?</c>)`), text);

	it('shows the text of an empty cell and keeps it through a refresh', async () => {
		const bytes = await fixture('calc-item', {
			[TABLE]: option('missingCaption="n/a"'),
			[SHEET]: shared('B6', '<c r="B6" s="2" t="inlineStr"><is><t>n/a</t></is></c>'),
		});
		const wb = await loadXlsx(bytes);
		expect(wb.warnings).toEqual([]);
		expect(report(wb).cellTexts).toEqual({ missing: 'n/a' });
		const edit = createEditSession(wb);
		// Veg loses its East record: the text shows where the value was.
		const data = dataSheet(wb);
		const rows = [1, 2, 3, 4, 5, 6].filter(
			(row) =>
				getCell(wb.sheets[data]!, row, 0)?.value === 'Veg' &&
				getCell(wb.sheets[data]!, row, 1)?.value === 'East',
		);
		for (const row of rows) edit.setCellInput(data, row, 1, 'West');
		edit.refreshPivotTable(0, report(wb).name);
		expect([valueAt(wb, 'B6'), valueAt(wb, 'B7')]).toEqual(['n/a', 'n/a']);
		const out = await saveXlsx(wb);
		expect(await partOf(out, TABLE)).toContain('missingCaption="n/a"');
		const again = await loadXlsx(out);
		expect(again.warnings).toEqual([]);
		expect(report(again).cellTexts).toEqual({ missing: 'n/a' });
	});

	it.each([
		['a number, when the saved cell is one', '<c r="B6" s="2"><v>0</v></c>', 0],
		['a text', '<c r="B6" s="2" t="inlineStr"><is><t>0</t></is></c>', '0'],
	])('reads a text that spells a number as %s', async (_name, cell, missing) => {
		const wb = await loadXlsx(
			await fixture('calc-item', {
				[TABLE]: option('missingCaption="0"'),
				[SHEET]: shared('B6', cell),
			}),
		);
		expect(wb.warnings).toEqual([]);
		expect(report(wb).cellTexts).toEqual({ missing });
		expect(pivotGrid(report(wb)).values[3]![1]).toBe(missing);
	});

	it('shows zero when the text is switched off', async () => {
		const wb = await loadXlsx(
			await fixture('calc-item', {
				[TABLE]: option('missingCaption="n/a" showMissing="0"'),
				[SHEET]: shared('B6', '<c r="B6" s="2"><v>0</v></c>'),
			}),
		);
		expect(wb.warnings).toEqual([]);
		expect(pivotGrid(report(wb)).values[3]![1]).toBe(0);
	});

	it('shows the text of errors only when it is switched on', async () => {
		const off = await loadXlsx(
			await fixture('calc-item-ratio', { [TABLE]: option('errorCaption="bad"') }),
		);
		expect(off.warnings).toEqual([]);
		expect(report(off).cellTexts).toBeUndefined();
		expect(pivotGrid(report(off)).values.at(-1)!.at(-1)).toEqual({ error: '#DIV/0!' });

		const on = await loadXlsx(
			await fixture('calc-item-ratio', {
				[TABLE]: option('errorCaption="bad" showError="1"'),
				[SHEET]: (xml) =>
					xml.replace(
						/<c r="([A-Z]\d+)"( s="\d+")? t="e">.*?<\/c>/g,
						'<c r="$1"$2 t="inlineStr"><is><t>bad</t></is></c>',
					),
			}),
		);
		expect(on.warnings).toEqual([]);
		expect(pivotGrid(report(on)).values.at(-1)!.at(-1)).toBe('bad');
		createEditSession(on).refreshPivotTable(0, report(on).name);
		const again = await loadXlsx(await saveXlsx(on));
		expect(again.warnings).toEqual([]);
		expect(report(again).cellTexts).toEqual({ error: 'bad' });
	});

	it('keeps a report whose cells do not show its texts read-only', async () => {
		const wb = await loadXlsx(
			await fixture('calc-item', { [TABLE]: option('missingCaption="-"') }),
		);
		expect(wb.sheets[0]!.pivotTables).toBeUndefined();
		expect(wb.warnings).toHaveLength(1);
	});
});

describe('formats of a report', () => {
	it('loads them as editable and keeps an untouched part byte for byte', async () => {
		const bytes = await withFormats();
		const wb = await loadXlsx(bytes);
		expect(wb.warnings).toEqual([]);
		expect(report(wb).formats).toHaveLength(3);
		expect(await partOf(await saveXlsx(wb), TABLE)).toBe(await partOf(bytes, TABLE));
	});

	it('writes the same formats after a refresh that changes nothing', async () => {
		const wb = await loadXlsx(await withFormats());
		createEditSession(wb).refreshPivotTable(0, report(wb).name);
		const out = await saveXlsx(wb);
		// `x/@v` leaves out its default, as everywhere in the definition.
		expect(block(await partOf(out, TABLE), 'formats')).toBe(
			FORMATS.replaceAll('<x v="0"/>', '<x/>'),
		);
		const again = await loadXlsx(out);
		expect(again.warnings).toEqual([]);
		expect(report(again).formats).toEqual(report(wb).formats);
		expect(['B', 'C', 'D', 'E'].map((col) => boldAt(again, `${col}6`))).toEqual(
			Array(4).fill(true),
		);
	});

	it('follows an item to its new position and leaves out what is gone', async () => {
		const wb = await loadXlsx(await withFormats());
		const edit = createEditSession(wb);
		const data = dataSheet(wb);
		// A category that sorts before Nuts moves it from the second to the third item.
		edit.setCellInput(data, 5, 0, 'Grain');
		edit.refreshPivotTable(0, report(wb).name);
		const row = pivotGrid(report(wb)).values.findIndex((line) => line[0] === 'Nuts') + 3;
		expect(row).toBe(7);
		expect([boldAt(wb, 'C6'), boldAt(wb, 'C7'), boldAt(wb, 'C8')]).toEqual([false, true, false]);
		const xml = await partOf(await saveXlsx(wb), TABLE);
		const formats = block(xml, 'formats')!;
		expect(formats).toContain('<reference field="0" count="1"><x v="2"/></reference>');
		const again = await loadXlsx(await saveXlsx(wb));
		expect(again.warnings).toEqual([]);
		expect(report(again).formats![0]!.area.references).toEqual([
			{ field: 'Category', attributes: {}, items: ['Nuts'] },
		]);

		for (let at = 1; at <= 6; at++)
			if (getCell(wb.sheets[data]!, at, 0)?.value === 'Nuts')
				edit.setCellInput(data, at, 0, 'Oats');
		edit.refreshPivotTable(0, report(wb).name);
		const gone = block(await partOf(await saveXlsx(wb), TABLE), 'formats')!;
		expect(gone).toContain('<formats count="2">');
		expect(gone).not.toContain('collapsedLevelsAreSubtotals');
		edit.undo();
		expect(boldAt(wb, 'C7')).toBe(true);
	});

	it('names the axis and place of a button again when its field moves', async () => {
		const wb = await loadXlsx(await withFormats());
		const edit = createEditSession(wb);
		edit.updatePivotTable(0, report(wb).name, { calculatedItems: [] });
		edit.updatePivotTable(0, report(wb).name, { rowField: 'Region', columnField: 'Category' });
		const xml = block(await partOf(await saveXlsx(wb), TABLE), 'formats')!;
		expect(xml).toContain('field="0" type="button"');
		expect(xml).toContain('axis="axisCol" fieldPosition="0"');
		// With another field on both axes the button is gone.
		edit.updatePivotTable(0, report(wb).name, { rowField: 'Region', columnField: '' });
		expect(block(await partOf(await saveXlsx(wb), TABLE), 'formats')).not.toContain('button');
	});

	it('keeps the look of values that are summarized another way', async () => {
		const wb = await loadXlsx(await withFormats());
		const edit = createEditSession(wb);
		edit.updatePivotTable(0, report(wb).name, { calculatedItems: [] });
		edit.updatePivotTable(0, report(wb).name, { aggregate: 'average' });
		expect(['C5', 'C6', 'D6', 'C7'].map((ref) => boldAt(wb, ref))).toEqual([
			false,
			true,
			true,
			false,
		]);
	});

	it('does not give the format of a removed value field to one that was there before', async () => {
		const wb = await loadXlsx(await withFormats());
		const edit = createEditSession(wb);
		const { name } = report(wb);
		const count = { field: 'Amount', aggregate: 'count', caption: 'N' } as const;
		edit.updatePivotTable(0, name, { calculatedItems: [] });
		edit.updatePivotTable(0, name, { additionalValues: [count] });
		expect(report(wb).formats![1]!.area.references![0]!.measures).toEqual([0]);
		edit.updatePivotTable(0, name, {
			aggregate: 'count',
			valueCaption: 'N',
			additionalValues: [],
		});
		// The second format was about the sums of West; the counts were never formatted.
		expect(report(wb).formats).toHaveLength(2);
		expect(block(await partOf(await saveXlsx(wb), TABLE), 'formats')).not.toContain('4294967294');
	});

	it('gives an item its look back when a filter shows it again', async () => {
		const wb = await loadXlsx(await withFormats());
		const edit = createEditSession(wb);
		const { name } = report(wb);
		edit.updatePivotTable(0, name, { itemFilters: [{ field: 'Category', hidden: ['Nuts'] }] });
		expect(['B5', 'B6', 'B7'].map((ref) => boldAt(wb, ref))).toEqual([false, false, false]);
		expect(getCell(wb.sheets[0]!, 7, 1)).toBeUndefined();
		expect(await partOf(await saveXlsx(wb), TABLE)).toContain('<formats count="3">');
		edit.updatePivotTable(0, name, { itemFilters: [] });
		expect(['B5', 'B6', 'B7'].map((ref) => boldAt(wb, ref))).toEqual([false, true, false]);
	});

	it.each([
		[
			'an item that is not listed',
			(xml: string) =>
				xml.replace(
					'<x v="1"/></reference></references></pivotArea></format><format dxfId="1">',
					'<x v="9"/></reference></references></pivotArea></format><format dxfId="1">',
				),
		],
		[
			'an item by position',
			(xml: string) =>
				xml.replace(
					'<reference field="0" count="1">',
					'<reference field="0" count="1" byPosition="1">',
				),
		],
		['an unknown option', (xml: string) => xml.replace('type="button"', 'type="button" other="1"')],
	])('keeps a report read-only when a format names %s', async (_name, change) => {
		const wb = await loadXlsx(
			await withFormats({
				[TABLE]: (xml) =>
					xml.replace('<pivotTableStyleInfo', `${change(FORMATS)}<pivotTableStyleInfo`),
			}),
		);
		expect(change(FORMATS)).not.toBe(FORMATS);
		expect(wb.sheets[0]!.pivotTables).toBeUndefined();
	});

	it('keeps such a report out of a shared room', async () => {
		const wb = await loadXlsx(await withFormats());
		expect(pivotShareable(report(wb))).toBe(false);
		expect(pivotUnsharedReason(report(wb))).toBe('formats');
	});
});

describe('conditional formats of a report', () => {
	const rule = (sqref: string, priority: number, pivot = ' pivot="1"') =>
		`<conditionalFormatting${pivot} sqref="${sqref}"><cfRule type="cellIs" dxfId="0" priority="${priority}" operator="greaterThan"><formula>10</formula></cfRule></conditionalFormatting>`;
	const link = (priority: number, references: string) =>
		`<conditionalFormat priority="${priority}"><pivotAreas count="1"><pivotArea type="data" collapsedLevelsAreSubtotals="1" fieldPosition="0"><references count="1">${references}</references></pivotArea></pivotAreas></conditionalFormat>`;
	const ALL = link(
		2,
		'<reference field="4294967294" count="1" selected="0"><x v="0"/></reference>',
	);
	const NUTS = link(1, '<reference field="0" count="1" selected="0"><x v="1"/></reference>');
	const withRules = () =>
		fixture('calc-item', {
			[TABLE]: (xml) =>
				xml.replace(
					'<pivotTableStyleInfo',
					`<conditionalFormats count="2">${ALL}${NUTS}</conditionalFormats><pivotTableStyleInfo`,
				),
			[STYLES]: styles,
			[SHEET]: (xml) =>
				xml.replace(
					'<pageMargins',
					`${rule('H1:H9', 3, '')}${rule('B5:D7', 2)}${rule('B6:D6', 1)}<pageMargins`,
				),
		});
	const ranges = (wb: Workbook) =>
		Object.fromEntries(
			wb.sheets[0]!.conditionalFormats.map(({ ranges, rules }) => [
				rules[0]!.pivot ?? 'own',
				ranges.map(formatRange).join(' '),
			]),
		);

	it('moves the rules with their items and keeps their links', async () => {
		const bytes = await withRules();
		const wb = await loadXlsx(bytes);
		expect(wb.warnings).toEqual([]);
		expect(await partOf(await saveXlsx(wb), TABLE)).toBe(await partOf(bytes, TABLE));
		const edit = createEditSession(wb);
		edit.setCellInput(dataSheet(wb), 5, 0, 'Grain');
		edit.refreshPivotTable(0, report(wb).name);
		// The rule for all values takes in the new category; the one for Nuts goes down with it.
		expect(ranges(wb)).toEqual({ own: 'H1:H9', 1: 'B7:D7', 2: 'B5:D8' });
		const out = await saveXlsx(wb);
		const xml = block(await partOf(out, TABLE), 'conditionalFormats')!;
		expect(xml).toContain('priority="2"');
		expect(xml).toContain('<reference field="0" count="1" selected="0"><x v="2"/></reference>');
		const again = await loadXlsx(out);
		expect(again.warnings).toEqual([]);
		expect(ranges(again)).toEqual(ranges(wb));
		edit.undo();
		expect(ranges(wb)).toEqual({ own: 'H1:H9', 1: 'B6:D6', 2: 'B5:D7' });
	});

	it('gives the report the new number of a rule that was moved', async () => {
		const wb = await loadXlsx(await withRules());
		for (const { rules } of wb.sheets[0]!.conditionalFormats)
			for (const one of rules) one.priority += 4;
		const xml = await partOf(await saveXlsx(wb), TABLE);
		expect(xml.match(/<conditionalFormat [^>]*>/g)).toEqual([
			'<conditionalFormat priority="6">',
			'<conditionalFormat priority="5">',
		]);
	});

	it('takes the rules along when the fields move, as the report names their cells', async () => {
		const wb = await loadXlsx(await withRules());
		const edit = createEditSession(wb);
		const { name } = report(wb);
		edit.updatePivotTable(0, name, { calculatedItems: [] });
		expect(ranges(wb)).toEqual({ own: 'H1:H9', 1: 'B6:C6', 2: 'B5:C7' });
		// Nuts is the second column now; the totals stay out of both rules.
		edit.updatePivotTable(0, name, { rowField: 'Region', columnField: 'Category' });
		expect(ranges(wb)).toEqual({ own: 'H1:H9', 1: 'C5:C6', 2: 'B5:D6' });
		edit.updatePivotTable(0, name, {
			rowField: 'Category',
			columnField: '',
			secondRowField: 'Region',
		});
		expect(ranges(wb)).toEqual({ own: 'H1:H9', 1: 'C7', 2: 'C4:C5 C7 C9:C10' });
		const again = await loadXlsx(await saveXlsx(wb));
		expect(again.warnings).toEqual([]);
		expect(ranges(again)).toEqual(ranges(wb));
		while (edit.canUndo()) edit.undo();
		expect(ranges(wb)).toEqual({ own: 'H1:H9', 1: 'B6:D6', 2: 'B5:D7' });
	});

	it('refuses to move the fields when a rule does not cover what the report names', async () => {
		const wb = await loadXlsx(await withRules());
		const edit = createEditSession(wb);
		const { name } = report(wb);
		edit.updatePivotTable(0, name, { calculatedItems: [] });
		// The rule for all values leaves the last category out, which its area does not say.
		const all = wb.sheets[0]!.conditionalFormats.find(({ rules }) => rules[0]!.pivot === 2)!;
		all.ranges = [parseRange('B5:C6')!];
		const before = ranges(wb);
		expect(() =>
			edit.updatePivotTable(0, name, { rowField: 'Region', columnField: 'Category' }),
		).toThrow(/without its cells/);
		expect(ranges(wb)).toEqual(before);
	});

	it('keeps rules and looks on a value field that summarizes another way', async () => {
		const wb = await loadXlsx(await withRules());
		const edit = createEditSession(wb);
		const { name } = report(wb);
		edit.updatePivotTable(0, name, { calculatedItems: [] });
		edit.updatePivotTable(0, name, { aggregate: 'average' });
		expect(ranges(wb)).toEqual({ own: 'H1:H9', 1: 'B6:C6', 2: 'B5:C7' });
	});

	it('refuses a filter that leaves a rule without cells', async () => {
		const wb = await loadXlsx(await withRules());
		const edit = createEditSession(wb);
		const hide = [{ field: 'Category', hidden: ['Nuts'] }];
		expect(() => edit.updatePivotTable(0, report(wb).name, { itemFilters: hide })).toThrow(
			/without its cells/,
		);
		expect(ranges(wb)).toEqual({ own: 'H1:H9', 1: 'B6:D6', 2: 'B5:D7' });
	});

	it('drops the rule of an item that left the source, and all of them with the report', async () => {
		const wb = await loadXlsx(await withRules());
		const edit = createEditSession(wb);
		const data = dataSheet(wb);
		for (let at = 1; at <= 6; at++)
			if (getCell(wb.sheets[data]!, at, 0)?.value === 'Nuts')
				edit.setCellInput(data, at, 0, 'Oats');
		edit.refreshPivotTable(0, report(wb).name);
		expect(ranges(wb)).toEqual({ own: 'H1:H9', 2: 'B5:D7' });
		const xml = await partOf(await saveXlsx(wb), TABLE);
		expect(xml).toContain('<conditionalFormats count="1">');
		edit.deletePivotTable(0, report(wb).name);
		expect(ranges(wb)).toEqual({ own: 'H1:H9' });
	});

	it('stays read-only when a named rule is not one that can follow the cells', async () => {
		const wb = await loadXlsx(
			await fixture('calc-item', {
				[TABLE]: (xml) =>
					xml.replace(
						'<pivotTableStyleInfo',
						`<conditionalFormats count="1">${NUTS}</conditionalFormats><pivotTableStyleInfo`,
					),
			}),
		);
		expect(wb.sheets[0]!.pivotTables).toBeUndefined();
	});
});
