import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { beforeEach, describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import { shownConditionalFormats } from '../conditional-extensions';
import { createEditSession } from '../edit/session';
import type { ConditionalFormat, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { createWorkbook } from '../workbook';
import { saveXlsx } from './index';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const SHEET = 'xl/worksheets/sheet1.xml';
const REPORT = 'xl/pivotTables/pivotTable1.xml';
const BAR = '{11111111-2222-3333-4444-555555555555}';
const fixture = readFileSync(new URL('../__fixtures__/excel-pivot.xlsx', import.meta.url));
const R = (ref: string) => parseRange(ref)!;

const above = (priority: number, value: number) =>
	`<cfRule type="cellIs" priority="${priority}" operator="greaterThan"><formula>${value}</formula></cfRule>`;
const areas =
	'<pivotAreas count="1"><pivotArea type="data" collapsedLevelsAreSubtotals="1" fieldPosition="0"/></pivotAreas>';
const link = (priority: number) =>
	`<conditionalFormat priority="${priority}">${areas}</conditionalFormat>`;

interface Parts {
	rules: string;
	extension?: string;
	links: string;
	x14Links?: string;
}

/** Whether the report also has an option that keeps it as written, instead of one the editor edits. */
let isReadOnly = true;

/** The report of the fixture with rules it names. Rules of the extension keep a report as written. */
async function workbookWith({ rules, extension, links, x14Links }: Parts): Promise<Workbook> {
	const zip = await JSZip.loadAsync(fixture);
	const sheet = await zip.file(SHEET)!.async('string');
	zip.file(
		SHEET,
		sheet
			.replace('<pageMargins', `${rules}<pageMargins`)
			.replace(
				'</worksheet>',
				extension
					? `<extLst><ext xmlns:x14="${X14}" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings xmlns:xm="${XM}">${extension}</x14:conditionalFormattings></ext></extLst></worksheet>`
					: '</worksheet>',
			),
	);
	const report = await zip.file(REPORT)!.async('string');
	const count = links.split('<conditionalFormat ').length - 1;
	zip.file(
		REPORT,
		report
			.replace(' dataCaption=', `${isReadOnly ? ' asteriskTotals="1"' : ''}$&`)
			.replace(
				'<pivotTableStyleInfo',
				`${count ? `<conditionalFormats count="${count}">${links}</conditionalFormats>` : ''}<pivotTableStyleInfo`,
			)
			.replace(
				/(<x14:pivotTableDefinition [^>]*)\/>/,
				x14Links
					? `$1><x14:conditionalFormats count="1">${x14Links}</x14:conditionalFormats></x14:pivotTableDefinition>`
					: '$&',
			),
	);
	const workbook = await loadXlsx(await zip.generateAsync({ type: 'uint8array' }));
	const { carriedPivots, pivotTables } = workbook.sheets[0]!;
	const kept = isReadOnly || !!x14Links;
	expect([carriedPivots?.length ?? 0, pivotTables?.length ?? 0]).toEqual(kept ? [1, 0] : [0, 1]);
	return workbook;
}

/** What a save writes: the rules by block, and the priorities the report names. */
async function saved(workbook: Workbook) {
	const bytes = await saveXlsx(workbook);
	const zip = await JSZip.loadAsync(bytes);
	const sheet = await zip.file(SHEET)!.async('string');
	const report = await zip.file(REPORT)!.async('string');
	const blocks = [
		...sheet.matchAll(/<conditionalFormatting( pivot="1")? sqref="([^"]*)">(.*?)<\/conditional/g),
	].flatMap(([, pivot, sqref, body]) =>
		[...body!.matchAll(/priority="(\d+)".*?<formula>([^<]*)/g)].map(([, priority, formula]) => ({
			pivot: !!pivot,
			sqref,
			priority: Number(priority),
			formula,
		})),
	);
	const names = (tag: string) =>
		[...report.matchAll(new RegExp(`<${tag} [^>]*priority="(\\d+)"`, 'g'))].map(([, n]) =>
			Number(n),
		);
	return {
		bytes,
		sheet,
		report,
		blocks,
		links: names('conditionalFormat'),
		x14Links: names('x14:conditionalFormat'),
	};
}

const two: Parts = {
	rules: `<conditionalFormatting pivot="1" sqref="B3:C4">${above(1, 10)}</conditionalFormatting><conditionalFormatting pivot="1" sqref="D3:D4">${above(2, 20)}</conditionalFormatting>`,
	links: link(1) + link(2),
};
const plain = (value: string): ConditionalFormat => ({
	ranges: [R('F1:F9')],
	rules: [{ type: 'cellIs', operator: 'greaterThan', formulas: [value], style: {}, priority: 1 }],
});

describe.each([
	['kept as written', true],
	['the editor edits', false],
])('the conditional formatting rules of a PivotTable %s on save', (_name, readOnly) => {
	beforeEach(() => {
		isReadOnly = readOnly;
	});

	it('keeps the mark and the names in the report', async () => {
		const workbook = await workbookWith(two);
		expect(
			workbook.sheets[0]!.conditionalFormats.flatMap(({ rules }) => rules.map((r) => r.pivot)),
		).toEqual([1, 2]);
		const file = await saved(workbook);
		expect(file.blocks).toEqual([
			{ pivot: true, sqref: 'B3:C4', priority: 1, formula: '10' },
			{ pivot: true, sqref: 'D3:D4', priority: 2, formula: '20' },
		]);
		expect(file.links).toEqual([1, 2]);
		expect(file.report).toContain(areas);
		const again = await loadXlsx(file.bytes);
		expect(again.sheets[0]!.conditionalFormats).toEqual(workbook.sheets[0]!.conditionalFormats);
	});

	it('gives the report the new priorities after rules are added and reordered', async () => {
		const workbook = await workbookWith(two);
		const session = createEditSession(workbook, { recalc: false });
		session.addConditionalFormat(0, plain('5'));
		const added = await saved(workbook);
		expect(added.blocks).toEqual([
			{ pivot: true, sqref: 'B3:C4', priority: 2, formula: '10' },
			{ pivot: true, sqref: 'D3:D4', priority: 3, formula: '20' },
			{ pivot: false, sqref: 'F1:F9', priority: 1, formula: '5' },
		]);
		expect(added.links).toEqual([2, 3]);

		session.setConditionalRulePriority(0, 1, 0, 1);
		const moved = await saved(workbook);
		expect(moved.links).toEqual([3, 1]);
		// A second save starts from the file as opened, and so does one after opening the result.
		expect((await saved(workbook)).links).toEqual([3, 1]);
		const reopened = await loadXlsx(moved.bytes);
		createEditSession(reopened, { recalc: false }).setConditionalRulePriority(0, 0, 0, 1);
		expect((await saved(reopened)).links).toEqual([1, 2]);
	});

	it('takes the name of a deleted rule out of the report', async () => {
		const workbook = await workbookWith(two);
		const session = createEditSession(workbook, { recalc: false });
		session.removeConditionalFormat(0, 0);
		const one = await saved(workbook);
		expect(one.blocks).toEqual([{ pivot: true, sqref: 'D3:D4', priority: 1, formula: '20' }]);
		expect(one.links).toEqual([1]);
		expect(one.report).toContain('<conditionalFormats count="1">');

		session.clearConditionalFormats(0);
		const none = await saved(workbook);
		expect(none.blocks).toEqual([]);
		expect(none.report).not.toContain('conditionalFormats');
		session.undo();
		session.undo();
		expect((await saved(workbook)).links).toEqual([1, 2]);
	});

	it('moves the rules and the report together when rows are inserted', async () => {
		const workbook = await workbookWith(two);
		createEditSession(workbook, { recalc: false }).insertRows(0, 0, 2);
		const file = await saved(workbook);
		expect(file.blocks.map(({ pivot, sqref }) => [pivot, sqref])).toEqual([
			[true, 'B5:C6'],
			[true, 'D5:D6'],
		]);
		expect(file.links).toEqual([1, 2]);
		expect(file.report).toContain('<location ref="A3:D7"');
	});

	it('makes a rule with another area, and a copy, a rule of the sheet', async () => {
		const workbook = await workbookWith(two);
		const session = createEditSession(workbook, { recalc: false });
		const [first] = workbook.sheets[0]!.conditionalFormats;
		session.replaceConditionalFormat(0, 0, { ...first!, ranges: [R('B3:C9')] });
		const wider = await saved(workbook);
		expect(wider.blocks.map(({ pivot }) => pivot)).toEqual([false, true]);
		expect(wider.links).toEqual([2]);
		session.undo();

		session.paste(0, R('H3'), session.copy(0, R('B3:C4')));
		const copied = await saved(workbook);
		const marks = copied.blocks.map(({ pivot, sqref }) => [sqref, pivot]);
		expect(marks).toEqual(
			expect.arrayContaining([
				['B3:C4', true],
				['H3:I4', false],
			]),
		);
		expect(copied.links).toHaveLength(2);
	});

	it('writes one rule for each name when a rule was duplicated', async () => {
		const workbook = await workbookWith(two);
		const formats = workbook.sheets[0]!.conditionalFormats;
		const copy = structuredClone(formats[0]!);
		copy.rules[0]!.priority = 3;
		formats.push(copy);
		const file = await saved(workbook);
		expect(file.blocks.map(({ pivot }) => pivot)).toEqual([true, true, false]);
		expect(file.links).toEqual([1, 2]);
	});

	it('marks the extension of a data bar too', async () => {
		const workbook = await workbookWith({
			rules: `<conditionalFormatting pivot="1" sqref="B3:C4"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext xmlns:x14="${X14}" uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>${BAR}</x14:id></ext></extLst></cfRule></conditionalFormatting>`,
			extension: `<x14:conditionalFormatting pivot="1"><x14:cfRule type="dataBar" id="${BAR}"><x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar></x14:cfRule><xm:sqref>B3:C4</xm:sqref></x14:conditionalFormatting>`,
			links: '',
			x14Links: `<x14:conditionalFormat priority="1" id="${BAR}">${areas.replace(/(<\/?)(?=pivot)/g, '$1x14:')}</x14:conditionalFormat>`,
		});
		createEditSession(workbook, { recalc: false }).addConditionalFormat(0, plain('5'));
		const file = await saved(workbook);
		expect(file.sheet).toMatch(/<conditionalFormatting pivot="1" sqref="B3:C4"><cfRule [^>]*"2"/);
		expect(file.sheet).toMatch(/<x14:conditionalFormatting [^>]*pivot="1"/);
		expect(file.x14Links).toEqual([2]);
	});

	it('keeps the priority of an icon rule of the extension its own', async () => {
		const icons = (id: string) =>
			`<x14:conditionalFormatting pivot="1"><x14:cfRule type="iconSet" priority="2" id="${id}"><x14:iconSet iconSet="3Stars"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>D3:D4</xm:sqref></x14:conditionalFormatting>`;
		const parts = {
			rules: `<conditionalFormatting pivot="1" sqref="B3:C4">${above(1, 10)}</conditionalFormatting>`,
			extension: icons(BAR),
			links: link(1),
		};
		const byNumber = await workbookWith({
			...parts,
			x14Links: `<x14:conditionalFormat priority="2" id="${BAR}"/>`,
		});
		// The added rule and the one of the report are 1 and 2 now, and the icons were 2.
		createEditSession(byNumber, { recalc: false }).addConditionalFormat(0, plain('5'));
		const file = await saved(byNumber);
		expect(file.links).toEqual([2]);
		expect(file.x14Links).toEqual([3]);
		expect(file.sheet).toMatch(/<x14:cfRule [^>]*priority="3"/);

		const byId = await workbookWith({
			...parts,
			x14Links: `<x14:conditionalFormat id="${BAR}"/>`,
		});
		expect((await saved(byId)).report).toMatch(/<x14:conditionalFormat [^>]*id="\{1111/);
	});

	it('keeps the order around a rule of the extension through edits and undo', async () => {
		const icons = `<x14:conditionalFormatting pivot="1"><x14:cfRule type="iconSet" priority="2" id="${BAR}"><x14:iconSet iconSet="3Stars"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>D3:D4</xm:sqref></x14:conditionalFormatting>`;
		const workbook = await workbookWith({
			rules: `<conditionalFormatting pivot="1" sqref="B3:C4">${above(1, 10)}</conditionalFormatting><conditionalFormatting sqref="B8:C9">${above(3, 30)}</conditionalFormatting>`,
			extension: icons,
			links: link(1),
			x14Links: `<x14:conditionalFormat priority="2" id="${BAR}"/>`,
		});
		const sheet = workbook.sheets[0]!;
		const session = createEditSession(workbook, { recalc: false });
		// The rules in the order they are evaluated, the icons of the report among them.
		const order = () =>
			shownConditionalFormats(sheet)
				.flatMap(({ rules }) => rules)
				.sort((a, b) => a.priority - b.priority)
				.map((rule) => ('formulas' in rule ? rule.formulas[0] : rule.type));
		expect(order()).toEqual(['10', 'iconSet', '30']);
		session.addConditionalFormat(0, plain('5'));
		session.addConditionalFormat(0, plain('6'));
		expect(order()).toEqual(['6', '5', '10', 'iconSet', '30']);
		const file = await saved(workbook);
		expect(file.links).toEqual([3]);
		expect(file.x14Links).toEqual([4]);
		expect(file.sheet).toMatch(/<x14:cfRule [^>]*priority="4"/);

		// The rule moved to the top does not take the icons with it.
		session.setConditionalRulePriority(0, 1, 0, 1);
		expect(order()).toEqual(['30', '6', '5', '10', 'iconSet']);
		session.removeConditionalFormat(0, 2);
		expect(order()).toEqual(['30', '6', '10', 'iconSet']);
		for (let i = 0; i < 4; i++) session.undo();
		expect(order()).toEqual(['10', 'iconSet', '30']);
		expect(sheet.keptRules).toEqual({ [BAR]: [2, 2] });
		expect((await saved(workbook)).x14Links).toEqual([2]);
	});

	it('numbers a rule kept as read on a sheet without a report', async () => {
		const source = createWorkbook({ sheets: ['Sheet1', 'Other'] });
		source.sheets[0]!.preserved.set('extLst', [
			`<extLst><ext xmlns:x14="${X14}" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings xmlns:xm="${XM}"><x14:conditionalFormatting><x14:cfRule type="expression" priority="1" id="${BAR}"><xm:f>Other!A1&gt;0</xm:f></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`,
		]);
		// Reading the file notes which rules stay as read.
		const workbook = await loadXlsx(await saveXlsx(source));
		expect(workbook.sheets[0]!.keptRules).toEqual({ [BAR]: [1, 1] });
		createEditSession(workbook, { recalc: false }).addConditionalFormat(0, plain('5'));
		const zip = await JSZip.loadAsync(await saveXlsx(workbook));
		const xml = await zip.file(SHEET)!.async('string');
		expect(xml).toMatch(/<cfRule type="cellIs"[^>]* priority="1"/);
		expect(xml).toMatch(/<x14:cfRule [^>]*priority="2"/);
	});

	it.each(['Limits!$A$1', 'SUMMARY!$A$1'])(
		'leaves a plain icon rule with the limit %s with its report',
		async (limit) => {
			const cfvos = `<cfvo type="percent" val="0"/><cfvo type="num" val="4"/><cfvo type="formula" val="${limit}"/>`;
			const workbook = await workbookWith({
				rules: `<conditionalFormatting pivot="1" sqref="B3:C4"><cfRule type="iconSet" priority="1"><iconSet>${cfvos}</iconSet></cfRule></conditionalFormatting>`,
				links: link(1),
			});
			const file = await saved(workbook);
			expect(file.sheet).toContain('<conditionalFormatting pivot="1" sqref="B3:C4">');
			expect(file.sheet).toContain(`val="${limit}"`);
			expect(file.sheet).not.toContain('x14:cfRule');
			expect(file.links).toEqual([1]);
		},
	);

	it('writes ordinary rules on a sheet that has no report', async () => {
		// As a room can bring them to a workbook of its own.
		const workbook = createWorkbook();
		workbook.sheets[0]!.conditionalFormats = (
			await workbookWith(two)
		).sheets[0]!.conditionalFormats;
		const zip = await JSZip.loadAsync(await saveXlsx(workbook));
		const xml = await zip.file(SHEET)!.async('string');
		expect(xml).toContain('<conditionalFormatting sqref="B3:C4">');
		expect(xml).not.toContain('pivot=');
	});
});
