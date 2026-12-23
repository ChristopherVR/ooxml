import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import { LEFT_OUT_MESSAGE, scanUpdate, MIN_BYTES_PER_STRUCT } from '../../collab/index';
import { putCell } from '../cells';
import { dataBarAppearance } from '../layout/data-bar-appearance';
import type { ConditionalFormat, ConditionalRule } from '../model';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { createWorkbook } from '../workbook';
import { readSharedWorkbook, writeSharedWorkbook } from './adapter';
import { conditionalSpec, linkSpec, tableSpec, validationSpec } from './part-specs';
import { sharedWorkbook } from './schema';
import { isCellStyle } from './styles';
import { peer, sync } from './test-support/peers';

describe('conditionalSpec.decode', () => {
	const percent = { type: 'percent', value: '0' };
	const thresholds = [percent, percent, percent];
	const format = (rule: Record<string, unknown>) => ({
		ranges: [{ start: { row: 0, col: 0 }, end: { row: 2, col: 0 } }],
		rules: [{ type: 'iconSet', iconSet: '3Arrows', thresholds, priority: 1, ...rule }],
	});
	const icon = { set: '3Flags', index: 2 };

	it('takes icons that exist, one per threshold, and refuses others', () => {
		const good = format({ icons: [icon, null, icon], formula: 'A1>0' });
		expect(conditionalSpec.decode(good)?.rules[0]).toMatchObject({ icons: [icon, null, icon] });
		for (const bad of [
			{ icons: [icon] },
			{ icons: 'x' },
			{ icons: [icon, undefined, icon] },
			{ icons: [icon, { set: '3Flags', index: 3 }, icon] },
			{ icons: [icon, { set: '<svg>', index: 0 }, icon] },
			{ formula: 'A'.repeat(8193) },
			{ formula: 1 },
			{ thresholds: undefined, formula: '1' },
			{ thresholds: [] },
			{ thresholds: [percent, percent] },
			{ thresholds: [percent, percent, {}] },
			{ thresholds: [...thresholds, percent] },
			{ iconSet: '3Unknown' },
			{ iconSet: '4Arrows' },
			{ iconSet: '4Arrows', thresholds: [...thresholds, percent], icons: [icon, icon, icon] },
		])
			expect(conditionalSpec.decode(format(bad))).toBeUndefined();
	});

	it('refuses a rule of any type without what saving it reads', () => {
		const fill = { pattern: 'solid', bgColor: { rgb: 'FFFF0000' } };
		const style = { fill: { type: 'pattern', ...fill } };
		const bar = (extensionXml: string | null) => ({
			type: 'dataBar',
			min: { type: 'min' },
			max: { type: 'max' },
			color: { rgb: 'FF638EC6' },
			extensionId: '{11111111-2222-3333-4444-555555555555}',
			extensionXml,
		});
		const only = (rule: Record<string, unknown>) =>
			conditionalSpec.decode({ ...format({}), rules: [{ priority: 1, ...rule }] });
		for (const good of [
			{ type: 'expression', formula: 'A1>1', style },
			{ type: 'cellIs', operator: 'between', formulas: ['1', '2'], style, laterField: null },
			{ type: 'colorScale', thresholds: [{ type: 'min' }], colors: [{ theme: 4, tint: -0.5 }] },
			{ type: 'timePeriod', timePeriod: 'today', style: { font: { bold: true } } },
			{ type: 'containsBlanks', style: {} },
			bar('<x14:cfRule type="dataBar"/>'),
		])
			expect(only(good)).toBeDefined();
		for (const bad of [
			null,
			{ type: 'expression', formula: 'A1>1' },
			{ type: 'expression', formula: 'A1>1', style, priority: null },
			{ type: 'expression', formula: 'A1>1', style: { fill } },
			{ type: 'expression', formula: 'A1>1', style: { fill: { ...fill, type: 'x' } } },
			{ type: 'expression', formula: 'A1>1', style: { fill: { type: 'gradient' } } },
			{ type: 'expression', formula: 'A1>1', style: { numFmt: null } },
			{ type: 'expression', formula: 'A1>1', style: { font: { color: { rgb: 5 } } } },
			{ type: 'cellIs', operator: 'between', style },
			{ type: 'colorScale', thresholds: [{ type: 'min' }] },
			{ type: 'colorScale', thresholds: [{ type: 'min' }], colors: [null] },
			{ type: 'timePeriod', timePeriod: 'someday', style },
			{ type: 'laterType', style },
			bar('x'.repeat(65_537)),
			bar(null),
		])
			expect(only(bad as Record<string, unknown>)).toBeUndefined();
	});

	it('refuses a validation whose fields are not what saving it reads', () => {
		const ranges = [{ start: { row: 0, col: 0 }, end: { row: 1, col: 0 } }];
		const list = { ranges, type: 'list', formula1: '"a,b"', showDropDown: true, laterField: 1 };
		expect(validationSpec.decode(list)).toEqual(list);
		for (const bad of [
			{ formula1: 5 },
			{ formula2: null },
			{ error: {} },
			{ promptTitle: ['x'] },
			{ operator: 1 },
			{ showErrorMessage: 'no' },
			{ extensionXml: {} },
			{ type: undefined },
			{ ranges: undefined },
		])
			expect(validationSpec.decode({ ...list, ...bad })).toBeUndefined();
	});

	it('saves what an entry says when the markup it keeps cannot be read', async () => {
		const workbook = createWorkbook();
		const sheet = workbook.sheets[0]!;
		const ranges = [{ start: { row: 0, col: 0 }, end: { row: 3, col: 0 } }];
		for (const [n, kept] of ['<', '<other/>', '<x14:cfRule/>'].entries()) {
			sheet.conditionalFormats.push({
				ranges,
				rules: [
					{
						type: 'dataBar',
						priority: n + 1,
						min: { type: 'min' },
						max: { type: 'max' },
						color: { rgb: 'FF638EC6' },
						extensionId: `{11111111-2222-3333-4444-55555555555${n}}`,
						extensionXml: kept,
					},
				],
			});
			sheet.dataValidations.push({
				ranges: [{ start: { row: n, col: 3 }, end: { row: n, col: 3 } }],
				type: 'whole',
				operator: 'equal',
				formula1: '7',
				extensionXml: kept,
			});
			sheet.comments.push({
				address: { row: n, col: 5 },
				author: 'Ada',
				text: 'Said',
				replies: [],
				date: '2026-01-01T00:00:00Z',
				threadedXml: kept,
				threadedPersons: { '{11111111-2222-3333-4444-555555555555}': kept },
			});
		}
		dataBarAppearance(
			sheet.conditionalFormats[0]!.rules[0] as Extract<ConditionalRule, { type: 'dataBar' }>,
			workbook,
		);
		const again = (await loadXlsx(await saveXlsx(workbook))).sheets[0]!;
		expect(again.conditionalFormats.map(({ rules }) => rules[0]!.type)).toEqual(
			Array(3).fill('dataBar'),
		);
		expect(again.dataValidations.map(({ formula1 }) => formula1)).toEqual(['7', '7', '7']);
		expect(again.comments.map(({ text }) => text)).toEqual(['Said', 'Said', 'Said']);
	});

	it('keeps a rule peers would refuse with the peer it is from', () => {
		const odd = format({ iconSet: '3Unknown' }) as unknown as ConditionalFormat;
		expect(conditionalSpec.encode(odd)).toBeUndefined();
		const workbook = createWorkbook();
		workbook.sheets[0]!.conditionalFormats.push(odd);
		const a = peer(workbook, undefined, 1);
		const b = peer(createWorkbook(), a, 2);
		b.edit.addConditionalFormat(0, format({}) as unknown as ConditionalFormat);
		sync(a, b);
		expect(a.edit.workbook.sheets[0]!.conditionalFormats).toHaveLength(2);
		expect(b.edit.workbook.sheets[0]!.conditionalFormats).toHaveLength(1);
	});

	it('takes the number a PivotTable knows a rule by, and nothing else there', () => {
		expect(conditionalSpec.decode(format({ pivot: 4 }))?.rules[0]).toMatchObject({ pivot: 4 });
		for (const pivot of ['4', -1, 1.5, 2 ** 31, null, {}, true])
			expect(conditionalSpec.decode(format({ pivot }))).toBeUndefined();
	});
});

describe('tableSpec.decode', () => {
	const at = (row: number, col: number) => ({ row, col });
	const column = { name: 'Kind', sourceId: 1 };
	const table = {
		id: 1,
		name: 'Table1',
		displayName: 'Table1',
		range: { start: at(0, 0), end: at(2, 0) },
		columns: [column],
		headerRow: true,
		totalsRow: false,
		styleName: 'TableStyleMedium2',
		laterField: { of: 'a later build' },
	};

	it('takes a table as it was written, but for what belongs to one package or user', () => {
		expect(tableSpec.decode(table)).toEqual(table);
		const { styleName: _style, ...plain } = table;
		expect(tableSpec.decode(plain)).toEqual(plain);
		const foreign = { ...table, partName: 'xl/workbook.xml', hostQuery: { connectionId: 1 } };
		const viewed = { ...foreign, columns: [{ ...column, viewCriteria: [] }] };
		expect(tableSpec.decode(viewed)).toEqual(table);
		const refused: string[] = [];
		const sorted = { ...table, sortState: { range: null } };
		expect(tableSpec.decode(sorted, (field) => refused.push(field))).toEqual(table);
		expect(refused).toEqual(['sort']);
	});

	it.each<[string, Record<string, unknown>]>([
		['a column that is null', { columns: [null] }],
		['a column that is a list', { columns: [[]] }],
		['a column without a name', { columns: [{ sourceId: 1 }] }],
		['a column whose name is no text', { columns: [{ name: 5 }] }],
		['a column left empty', { columns: new Array(1) }],
		['columns that are no list', { columns: { length: 1 } }],
		['a formula that is no text', { columns: [{ ...column, calculatedColumnFormula: {} }] }],
		['a checklist that is no list', { columns: [{ ...column, filter: { values: 'x' } }] }],
		['a style that is null', { styleName: null }],
		['a name that is no text', { displayName: 1 }],
		['no id', { id: undefined }],
		['a range that ends before it starts', { range: { start: at(2, 0), end: at(0, 0) } }],
		['no range', { range: 'A1:A3' }],
	])('refuses one with %s', (_name, bad) => {
		expect(tableSpec.decode({ ...table, ...bad })).toBeUndefined();
	});
});

describe('the formats of a room', () => {
	const style = {
		font: { name: 'Calibri', size: 11, color: { theme: 1 } },
		fill: { type: 'pattern', pattern: 'none' },
		border: {},
		numFmt: 'General',
	};

	it('are read as they were written', () => {
		const stops = [{ position: 0, color: { rgb: 'FF00FF00' } }];
		for (const good of [
			style,
			...createWorkbook().styles,
			{ ...style, font: {} },
			{ ...style, fill: { type: 'gradient', gradient: 'linear', degree: 90, stops } },
			{ ...style, border: { left: { style: 'thin' }, diagonalUp: true }, laterField: null },
			{ ...style, alignment: { horizontal: 'center', textRotation: 255 } },
		])
			expect(isCellStyle(good)).toBe(true);
	});

	it.each<[string, unknown]>([
		['no format', null],
		['a fill without a type', { ...style, fill: {} }],
		['a fill of another type', { ...style, fill: { type: 'picture' } }],
		['a pattern that is not named', { ...style, fill: { type: 'pattern' } }],
		['a gradient without colours', { ...style, fill: { type: 'gradient', gradient: 'linear' } }],
		['no fill', { ...style, fill: undefined }],
		['a colour that is null', { ...style, font: { color: null } }],
		['a size that is null', { ...style, font: { size: null } }],
		['a size that is a list', { ...style, font: { size: [11] } }],
		['an edge that is text', { ...style, border: { left: 'thin' } }],
		['a number format that is a number', { ...style, numFmt: 14 }],
	])('are left out with %s', (_name, bad) => {
		expect(isCellStyle(bad)).toBe(false);
	});
});

describe('entries of a room', () => {
	it('leaves out an item that is no object and reads the others', () => {
		const doc = new Y.Doc();
		writeSharedWorkbook(doc, createWorkbook());
		const { sheets, parts } = sharedWorkbook(doc);
		const [sheet] = [...sheets.keys()];
		for (const [n, d] of [null, 1, 'x', [], true].entries())
			for (const part of ['comments', 'links', 'tables', 'charts', 'pictures'] as const)
				parts[part].set(`${sheet}/bad${n}`, { i: n, d });
		parts.links.set(`${sheet}/B2`, { i: 9, d: { r: 'B2', location: 'A1' } });
		const workbook = readSharedWorkbook(doc);
		expect(workbook.sheets[0]?.hyperlinks).toHaveLength(1);
		expect(workbook.warnings).toContain(LEFT_OUT_MESSAGE);
		// The next write takes the unreadable entries out.
		expect(() => writeSharedWorkbook(doc, workbook)).not.toThrow();
	});
});

describe('linkSpec.decode', () => {
	it('keeps the link fields a document holds', () => {
		expect(
			linkSpec.decode({
				r: 'A1',
				target: 'https://example.com/',
				location: 'Sheet2!A1',
				tooltip: 'Open',
				display: 'Example',
			}),
		).toEqual({
			range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
			target: 'https://example.com/',
			location: 'Sheet2!A1',
			tooltip: 'Open',
			display: 'Example',
		});
	});

	it('drops a script target and any field that is not text, and names them', () => {
		const refused: string[] = [];
		const link = linkSpec.decode(
			{ r: 'B2', target: 'javascript:alert(1)', tooltip: { toString: 'x' }, extra: '<b>' },
			(field) => refused.push(field),
		);
		expect(link).toEqual({ range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } } });
		expect(refused).toEqual(['target', 'tooltip']);
	});
});

// Every kind of target a workbook can hold, as the loader keeps them.
const TARGETS = [
	'https://example.com/a?b=1#c',
	'mailto:a@example.com',
	'tel:+15551234',
	'sip:alice@example.com',
	'msteams:/l/chat/0/0?users=a@example.com',
	'onenote:https://example.com/notes.one',
	'ftp://files.example.com/a.txt',
	'file:///C:/Reports/q1.xlsx',
	'Book2.xlsx',
	'../Docs/report.docx',
	'\\\\server\\share\\y.xlsx',
];

describe('hyperlinks shared with a peer', () => {
	it('reach the peer with every target the loader keeps', async () => {
		const source = createWorkbook();
		TARGETS.forEach((target, row) => {
			putCell(source.sheets[0]!, row, 0, { value: target });
			source.sheets[0]!.hyperlinks.push({
				range: { start: { row, col: 0 }, end: { row, col: 0 } },
				target,
			});
		});
		// The targets survive a save and load, so these are what a loaded workbook holds.
		const loaded = await loadXlsx(await saveXlsx(source));
		const targets = loaded.sheets[0]!.hyperlinks.map((link) => link.target);
		expect(targets).toEqual(TARGETS);

		const a = new Y.Doc();
		writeSharedWorkbook(a, loaded);
		const b = new Y.Doc();
		Y.applyUpdate(b, Y.encodeStateAsUpdate(a));
		const peer = readSharedWorkbook(b);
		expect(peer.sheets[0]!.hyperlinks.map((link) => link.target)).toEqual(TARGETS);
		expect(peer.warnings).not.toContain(LEFT_OUT_MESSAGE);
	});

	it('leave out only a script target, and say so', () => {
		const a = new Y.Doc();
		const source = createWorkbook();
		source.sheets[0]!.hyperlinks.push({
			range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
			target: 'tel:+15551234',
		});
		writeSharedWorkbook(a, source);
		const shared = sharedWorkbook(a);
		const [sheetKey] = [...shared.sheets.keys()];
		shared.parts.links.set(`${sheetKey}/B1`, { i: 1, d: { r: 'B1', target: 'javascript:x()' } });
		const peer = readSharedWorkbook(a);
		expect(peer.sheets[0]!.hyperlinks).toEqual([
			{ range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, target: 'tel:+15551234' },
			{ range: { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } } },
		]);
		expect(peer.warnings).toContain(LEFT_OUT_MESSAGE);
	});
});

describe('the update budget against real workbooks', () => {
	it('admits the first sync of the densest sheet at less than half its budget', () => {
		// Boolean cells are the densest content measured (see docs/shared/collab.md).
		const workbook = createWorkbook();
		for (let row = 0; row < 20_000; row++)
			for (let col = 0; col < 10; col++) putCell(workbook.sheets[0]!, row, col, { value: true });
		const doc = new Y.Doc();
		writeSharedWorkbook(doc, workbook);
		const update = Y.encodeStateAsUpdate(doc);
		const scan = scanUpdate(update);
		expect(scan.ok).toBe(true);
		if (scan.ok) expect(scan.structs * MIN_BYTES_PER_STRUCT * 2).toBeLessThan(update.byteLength);
	});
});
