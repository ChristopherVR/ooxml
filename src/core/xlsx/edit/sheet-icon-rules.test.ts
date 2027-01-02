// An icon rule of an older set with a threshold on another sheet: Excel keeps it only in the
// sheet's extension. It is a rule of the sheet like the others here, and goes back there on save.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { putCell } from '../cells';
import { shownConditionalFormats } from '../conditional-extensions';
import type { ConditionalRule } from '../model';
import { loadXlsx } from '../read/index';
import { CellViewCache } from '../ui/grid/view-cache';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const ID = '{11111111-2222-4333-8444-555555555555}';
const cfvo = (type: string, value: string) =>
	`<x14:cfvo type="${type}"><xm:f>${value}</xm:f></x14:cfvo>`;

interface Options {
	base?: ConditionalRule;
	sqref?: string;
	/** The third limit; `Limits!A1` is 80. */
	limit?: string;
	/** Changes the markup of the rule. */
	change?: (xml: string) => string;
}

/** 10, 50, 90 on Data with lights whose limits are 0, 40 and `Limits!A1` (80). */
async function lights({
	base,
	sqref = 'A1:A3',
	limit = 'Limits!$A$1',
	change = (xml) => xml,
}: Options = {}) {
	const source = createWorkbook({ sheets: ['Data', 'Limits'] });
	const data = source.sheets[0]!;
	[10, 50, 90].forEach((value, row) => putCell(data, row, 0, { value }));
	putCell(source.sheets[1]!, 0, 0, { value: 80 });
	if (base) data.conditionalFormats.push({ ranges: [parseRange('A1:A3')!], rules: [base] });
	const group = `<x14:conditionalFormatting><x14:cfRule type="iconSet" priority="2" id="${ID}"><x14:iconSet iconSet="3TrafficLights1">${cfvo('percent', '0')}${cfvo('num', '40')}${cfvo('num', limit)}</x14:iconSet></x14:cfRule><xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>`;
	data.preserved.set('extLst', [
		`<extLst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><ext xmlns:x14="${X14}" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings xmlns:xm="${XM}">${change(group)}</x14:conditionalFormattings></ext></extLst>`,
	]);
	const workbook = await loadXlsx(await saveXlsx(source));
	const sheet = workbook.sheets[0]!;
	const edit = createEditSession(workbook, { autoRowHeight: false });
	const icons = (rows = [0, 1, 2]) => {
		const cache = new CellViewCache({
			workbook: () => workbook,
			sheet: () => sheet,
			sheetIndex: () => 0,
			session: () => edit,
		});
		return rows.map((row) => cache.get(row, 0)?.icon?.index);
	};
	const xml = async () =>
		(await JSZip.loadAsync(await saveXlsx(workbook)))
			.file('xl/worksheets/sheet1.xml')!
			.async('string');
	/** The third limit of each icon rule of the sheet. */
	const limits = () =>
		sheet.conditionalFormats.flatMap(({ rules }) =>
			rules.map((rule) => rule.type === 'iconSet' && rule.thresholds[2]!.value),
		);
	return { workbook, sheet, edit, icons, xml, limits };
}
const arrows = (...values: string[]): ConditionalRule => ({
	type: 'iconSet',
	iconSet: '3Arrows',
	thresholds: values.map((value) => ({ type: 'num' as const, value })),
	priority: 1,
});

describe('an icon rule with a threshold on another sheet', () => {
	it('is a rule of the sheet that follows the cell of the other one', async () => {
		const { sheet, edit, icons } = await lights();
		expect(sheet.conditionalFormats).toEqual([
			{
				ranges: [parseRange('A1:A3')],
				rules: [
					{
						type: 'iconSet',
						iconSet: '3TrafficLights1',
						thresholds: [
							{ type: 'percent', value: '0' },
							{ type: 'num', value: '40' },
							{ type: 'num', value: 'Limits!$A$1' },
						],
						priority: 2,
						extensionId: ID,
					},
				],
			},
		]);
		expect(sheet.keptRules).toBeUndefined();
		expect(sheet.preserved.has('extLst')).toBe(false);
		expect(icons()).toEqual([0, 1, 2]);
		edit.setCellValue(1, 0, 0, 95);
		expect(icons()).toEqual([0, 1, 1]);
		edit.undo();
		expect(icons()).toEqual([0, 1, 2]);
	});

	it('filters by the icons', async () => {
		const { sheet, edit } = await lights();
		edit.setAutoFilter(0, parseRange('A1:A3')!);
		edit.setFilterCriteria(0, 0, { icon: { iconSet: '3TrafficLights1', iconId: 2 } });
		expect([1, 2].map((row) => sheet.rowInfo.get(row)?.hidden === true)).toEqual([true, false]);
	});

	it('is saved in the extension with its id, and follows rows and a renamed sheet', async () => {
		const { workbook, sheet, edit, icons, xml, limits } = await lights();
		const saved = await xml();
		expect(saved.match(/<x14:cfRule /g)).toHaveLength(1);
		expect(saved).not.toContain('<conditionalFormatting');
		expect(saved).toContain(`id="${ID}"`);
		expect(saved).toContain('Limits!$A$1');
		edit.insertRows(0, 0, 1);
		edit.insertRows(1, 0, 1);
		expect(icons([0, 1, 2, 3])).toEqual([undefined, 0, 1, 2]);
		edit.renameSheet(1, 'Bounds');
		expect(icons([1, 2, 3])).toEqual([0, 1, 2]);
		const again = await loadXlsx(await saveXlsx(workbook));
		expect(again.sheets[0]!.conditionalFormats).toEqual(sheet.conditionalFormats);
		expect(limits()).toEqual(['Bounds!$A$2']);
		edit.undo();
		edit.undo();
		expect(limits()).toEqual(['Limits!$A$1']);
	});

	it('stays in the extension when the other sheet is deleted', async () => {
		const { edit, xml, limits } = await lights();
		edit.deleteSheet(1);
		expect(limits()[0]).toContain('#REF!');
		const saved = await xml();
		expect(saved).not.toContain('<conditionalFormatting');
		expect(saved).toMatch(/<xm:f[^>]*>#REF!/);
	});

	it('takes its place among the rules of the sheet', async () => {
		const base = arrows('0', '20', '30');
		// The plain rule is above it, and only one icon shows.
		expect((await lights({ base })).icons()).toEqual([0, 2, 2]);
		const { icons, edit } = await lights({ base: { ...base, priority: 3 } });
		expect(icons()).toEqual([0, 1, 2]);
		edit.setConditionalRulePriority(0, 1, 0, 2);
		expect(icons()).toEqual([0, 2, 2]);
	});

	it('is saved as a plain rule once no threshold is on another sheet, and back', async () => {
		const { sheet, edit, xml } = await lights();
		const withLimit = (value: string) => {
			const format = structuredClone(sheet.conditionalFormats[0]!);
			const [rule] = format.rules;
			if (rule?.type === 'iconSet') rule.thresholds[2]!.value = value;
			edit.replaceConditionalFormat(0, 0, format);
		};
		withLimit('70');
		let saved = await xml();
		expect(saved).toContain('<cfvo type="num" val="70"/>');
		expect(saved).not.toContain('x14:cfRule');
		// A text with the mark of a sheet reference in it is none.
		withLimit('LEN("a!b")');
		expect(await xml()).not.toContain('x14:cfRule');
		withLimit("'It''s \"1\"'!$B$2");
		saved = await xml();
		expect(saved).not.toContain('<conditionalFormatting');
		expect(saved.match(/<x14:cfRule /g)).toHaveLength(1);
	});

	it('is copied, cleared and taken back like the others', async () => {
		const { sheet, edit, icons, xml } = await lights();
		edit.paste(0, parseRange('C1:C3')!, edit.copy(0, parseRange('A1:A3')!));
		expect(
			sheet.conditionalFormats.map(({ ranges, rules }) => [
				ranges[0]!.start.col,
				rules[0]!.type === 'iconSet' && rules[0]!.extensionId,
			]),
		).toEqual([
			[0, ID],
			[2, undefined],
		]);
		expect((await xml()).match(/<x14:cfRule /g)).toHaveLength(2);
		edit.clearConditionalFormats(0);
		expect(icons()).toEqual([undefined, undefined, undefined]);
		expect(await xml()).not.toContain('cfRule');
		edit.undo();
		expect(icons()).toEqual([0, 1, 2]);
	});

	it('keeps its id on one rule when inserted cells split it', async () => {
		const { sheet, edit } = await lights({ sqref: 'A1:A3 C1:C3', limit: 'Limits!A1' });
		edit.insertCellsShift(0, parseRange('A1:A2')!, 'down');
		const ids = sheet.conditionalFormats.flatMap(({ rules }) =>
			rules.map((rule) => rule.type === 'iconSet' && rule.extensionId),
		);
		expect(ids).toEqual([ID, undefined]);
	});

	it('stores the functions of a limit as the file does', async () => {
		const stored = '_xlfn.XLOOKUP(1,Limits!$A$1:$A$9,Limits!$B$1:$B$9)';
		const { xml, limits } = await lights({ limit: stored });
		expect(limits()).toEqual([stored.slice('_xlfn.'.length)]);
		expect(await xml()).toContain(`<xm:f>${stored}</xm:f>`);
	});

	it('is a plain rule when the sheet it names is its own', async () => {
		const { sheet, edit, xml } = await lights();
		for (const [limit, isPlain] of [
			['Data!$A$1', true],
			["'data'!$A$1", true],
			['[1]Data!$A$1', false],
			['Data!$A$1+Limits!$A$1', false],
		] as const) {
			const format = structuredClone(sheet.conditionalFormats[0]!);
			const [rule] = format.rules;
			if (rule?.type === 'iconSet') rule.thresholds[2]!.value = limit;
			edit.replaceConditionalFormat(0, 0, format);
			expect([limit, !(await xml()).includes('x14:cfRule')]).toEqual([limit, isPlain]);
		}
	});

	it('moves a limit of the type Number on its own sheet with the rows', async () => {
		const { sheet, edit } = await lights();
		edit.addConditionalFormat(0, {
			ranges: [parseRange('B1:B3')!],
			rules: [arrows('0', '$D$1', '$D$2')],
		});
		edit.insertRows(0, 0, 2);
		expect(sheet.conditionalFormats[1]!.rules).toMatchObject([
			{ thresholds: [{ value: '0' }, { value: '$D$3' }, { value: '$D$4' }] },
		]);
	});

	it('shows nothing for a rule without a usable area', async () => {
		const { icons } = await lights({ sqref: 'nowhere' });
		expect(icons()).toEqual([undefined, undefined, undefined]);
	});
});

it.each<[string, Options, boolean]>([
	// Nothing in it says what the extension is for, so what it is there for could be lost.
	['does not need the extension', { limit: '80' }, true],
	['has an attribute the model does not know', { change: add('<x14:cfRule ', 'new="1" ') }, true],
	['has one on a threshold', { change: add('<x14:cfvo ', 'new="1" ') }, true],
	[
		'has an extension of its group',
		{ change: add('</xm:sqref>', '<x14:extLst><ext uri="{A}"/></x14:extLst>') },
		true,
	],
	[
		'has an extension of its own',
		{ change: add('</x14:iconSet>', '<x14:extLst><ext uri="{A}"/></x14:extLst>') },
		false,
	],
	['is of a PivotTable', { change: add('<x14:conditionalFormatting', ' pivot="1"') }, true],
])('leaves a rule that %s as read', async (_name, options, isDrawn) => {
	const { sheet, icons, xml } = await lights(options);
	expect(sheet.conditionalFormats).toEqual([]);
	expect(sheet.keptRules).toEqual({ [ID]: [2, 2] });
	expect(shownConditionalFormats(sheet)).toHaveLength(isDrawn ? 1 : 0);
	expect(icons()).toEqual(isDrawn ? [0, 1, 2] : [undefined, undefined, undefined]);
	const [read] = sheet.preserved.get('extLst')!;
	const group = /<x14:cfRule .*<\/x14:conditionalFormatting>/s;
	expect(group.exec(await xml())?.[0]).toBe(group.exec(read!)![0]);
});

/** Puts `text` after the first `mark`. */
function add(mark: string, text: string) {
	return (xml: string) => xml.replace(mark, `${mark}${text}`);
}
