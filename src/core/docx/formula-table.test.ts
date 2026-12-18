import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { computedFields } from './computed-fields';
import { formulaFieldResult } from './formula-field';
import { cellNumber, formulaTableReferences } from './formula-table';
import { loadDocx } from './index';
import { formatMergeNumber } from './mail-merge/number-picture';
import type { DocumentModel, Paragraph, Table, TableCell } from './model';

const cell = (id: string, text: string, extra: Partial<TableCell> = {}): TableCell => ({
	paragraphs: [{ type: 'paragraph', id, runs: text ? [{ text }] : [] }],
	...extra,
});
const formula = (id: string, instr: string): TableCell => ({
	paragraphs: [
		{
			type: 'paragraph',
			id,
			runs: [
				{ text: '', fieldChar: 'begin' },
				{ text: '', fieldCode: ` ${instr} ` },
				{ text: '', fieldChar: 'separate' },
				{ text: 'saved', field: { instr: ` ${instr} ` } },
				{ text: '', fieldChar: 'end' },
			],
		},
	],
});

// An invoice: a header row, four amounts, and a total row whose label spans three columns.
const invoice: Table = {
	type: 'table',
	rows: [
		[cell('h1', 'Item'), cell('h2', 'Qty'), cell('h3', 'Rate'), cell('h4', 'Amount')],
		[cell('a1', 'Workshop'), cell('a2', '1'), cell('a3', '1,800.00'), cell('a4', '1,800.00')],
		[cell('b1', 'Design'), cell('b2', '1'), cell('b3', '2,400.00'), cell('b4', '$2,400.00')],
		[cell('c1', 'Guide'), cell('c2', '1'), cell('c3', '650.00'), cell('c4', '650.00')],
		[cell('d1', 'Templates'), cell('d2', '3'), cell('d3', '150.00'), cell('d4', '450.00')],
		[cell('t1', 'Total', { gridSpan: 3 }), formula('total', '=SUM(ABOVE) \\# "#,##0.00"')],
		[cell('l1', 'Line'), cell('l2', '2'), cell('l3', '5'), formula('left', '=PRODUCT(LEFT)')],
		[cell('r1', ''), formula('range', '=SUM(B2:B5)*2'), cell('r3', ''), cell('r4', '')],
	] as unknown as Table['rows'],
} as Table;

const model = (): DocumentModel => ({
	blocks: [invoice],
	page: {
		width: 816,
		height: 1056,
		marginTop: 96,
		marginRight: 96,
		marginBottom: 96,
		marginLeft: 96,
	},
	warnings: [],
});

const paragraphOf = (row: number, column: number) =>
	(invoice.rows[row] as TableCell[])[column]!.paragraphs[0] as Paragraph;

describe('formula table references', () => {
	it('reads cell numbers as Word does', () => {
		expect(cellNumber('1,800.00')).toBe(1800);
		expect(cellNumber(' $2,400.00 ')).toBe(2400);
		expect(cellNumber('(5)')).toBe(-5);
		expect(cellNumber('50%')).toBe(0.5);
		expect(cellNumber('Amount')).toBeUndefined();
		// Measured in Word 16: a cell starting with a number counts it; `Q1 2024` stops the sum.
		expect(cellNumber('5 apples')).toBe(5);
		expect(cellNumber('Q1 2024')).toBeUndefined();
		expect(cellNumber('')).toBeUndefined();
	});

	it('sums ABOVE up to the header, by grid column, with a number picture', () => {
		const fields = computedFields(model(), {
			errors: true,
			numberPicture: formatMergeNumber,
			tableReferences: formulaTableReferences,
		});
		const result = (row: number, column: number, instr: string) =>
			fields.result({ from: 0, instr }, paragraphOf(row, column))?.text;
		expect(result(5, 1, '=SUM(ABOVE) \\# "#,##0.00"')).toBe('5,300.00');
		expect(result(6, 3, '=PRODUCT(LEFT)')).toBe('10');
		expect(result(7, 1, '=SUM(B2:B5)*2')).toBe('12');
	});

	it('keeps the saved result until an update asks, as Word does', () => {
		const fields = computedFields(model(), { tableReferences: formulaTableReferences });
		expect(fields.result({ from: 0, instr: '=SUM(ABOVE)' }, paragraphOf(5, 1))).toBeUndefined();
	});

	it('reads bookmarks outside a table, as Word 16 does (=Amount*2 of "Total 5300 here")', () => {
		const outside: Paragraph = { type: 'paragraph', id: 'x', runs: [] };
		const marked: Paragraph = {
			type: 'paragraph',
			id: 'm',
			bookmarks: ['Amount'],
			runs: [{ text: 'Total 5,300 here' }],
		};
		const references = formulaTableReferences([marked, invoice])(outside);
		expect(formulaFieldResult('=amount*2', references)).toBe('10600');
		expect(formulaFieldResult('=SUM(ABOVE)', references)).toBeUndefined();
		expect(formulaFieldResult('=Missing+1', references)).toBe('!Undefined Bookmark, MISSING');
		expect(formulaFieldResult('=SUM(ABOVE)')).toBeUndefined();
		expect(formulaFieldResult('= 1234.5 \\# "#,##0.00"')).toBeUndefined();
		expect(formulaFieldResult('= 1234.5 \\# "#,##0.00"', undefined, formatMergeNumber)).toBe(
			'1,234.50',
		);
	});

	it('lets the services agreement sample open without a field notice', async () => {
		const bytes = readFileSync(
			new URL('../../../samples/docx/services-agreement-form.docx', import.meta.url),
		);
		const { model: loaded } = await loadDocx(bytes);
		expect(loaded.warnings.filter((warning) => /field codes|fields keep/i.test(warning))).toEqual(
			[],
		);
	});
});

describe('formula result formats and missing bookmarks (Word 16.0.20625, measured through COM)', () => {
	const table = (a: string, b: string): [Table, Paragraph] => {
		const total = formula('total', '=SUM(ABOVE)');
		const grid = {
			type: 'table',
			rows: [[cell('a', a)], [cell('b', b)], [total]],
		} as unknown as Table;
		return [grid, total.paragraphs[0] as Paragraph];
	};
	const sum = (a: string, b: string, instr = '=SUM(ABOVE)') => {
		const [grid, paragraph] = table(a, b);
		const references = formulaTableReferences([grid])(paragraph);
		return formulaFieldResult(instr, references);
	};

	it.each([
		['$1,000.00', '$10.00', '$1,010.00'],
		['$5.00', '$7.25', '$12.25'],
		['$5', '6.5', '$11.50'],
		['$5', '7', '$12.00'],
		['7', '$5.00', '$12.00'],
		['$1,000', '$10', '$1,010.00'],
		['$5.123', '$1', '$6.123'],
		['$5', '-$8', '($3.00)'],
		['$0.50', '$0.25', '$0.75'],
		['1,000', '2,000', '3,000'],
		['1,000.50', '12', '1,012.5'],
		['1,000', '5', '1,005'],
		['500', '600', '1100'],
		['5.00', '7.25', '12.25'],
		['12.50', '7', '19.5'],
		['5%', '7%', '0.12'],
	])('sums %s and %s into %s', (a, b, expected) => {
		expect(sum(a, b)).toBe(expected);
	});

	it('takes the currency of any cell a formula reads, and a picture overrides it', () => {
		expect(sum('$5.00', '$7.25', '=SUM(ABOVE)+1')).toBe('$13.25');
		expect(sum('$5.00', '$7.25', '=SUM(ABOVE)*2')).toBe('$24.50');
		expect(sum('$5.00', '$7.25', '=B1+B2')).toBe(undefined);
		expect(sum('$5.00', '$7.25', '=-SUM(ABOVE)')).toBe('($12.25)');
		expect(sum('1,000', '2,000', '=SUM(ABOVE)-6000')).toBe('-3,000');
		expect(sum('$5.00', '$7.25', '=SUM(ABOVE) \\# "0.0"')).toBeUndefined();
		const [grid, paragraph] = table('$5.00', '$7.25');
		const references = formulaTableReferences([grid])(paragraph);
		expect(formulaFieldResult('=SUM(ABOVE) \\# "0.0"', references, formatMergeNumber)).toBe('12.3');
	});

	it("shows Word's bold error for a name that is no bookmark", () => {
		const outside: Paragraph = { type: 'paragraph', id: 'x', runs: [] };
		const marked: Paragraph = { type: 'paragraph', id: 'm', bookmarks: ['Amount'], runs: [] };
		const references = formulaTableReferences([marked])(outside);
		// Word 16 draws "!Undefined Bookmark, MISSING" and then stray characters it left in memory.
		expect(formulaFieldResult('= Missing + 1', references)).toBe('!Undefined Bookmark, MISSING');
		expect(formulaFieldResult('= 2 * missing2 \\# "0.00"', references, formatMergeNumber)).toBe(
			'!Undefined Bookmark, MISSING2',
		);
		// A bookmark without a number, a table word outside a table and a name inside a call stay as saved.
		expect(formulaFieldResult('= Amount + 1', references)).toBeUndefined();
		expect(formulaFieldResult('= SUM(ABOVE)', references)).toBeUndefined();
		expect(formulaFieldResult('= SUM(Missing)', references)).toBeUndefined();
		const known = formulaTableReferences([marked], new Set(['elsewhere']))(outside);
		expect(formulaFieldResult('= Elsewhere + 1', known)).toBeUndefined();
	});

	it('writes the error in bold on an explicit update only', () => {
		const paragraph = formula('f', '= Missing + 1').paragraphs[0] as Paragraph;
		const doc = { ...model(), blocks: [paragraph] } as DocumentModel;
		const instr = '= Missing + 1';
		const quiet = computedFields(doc, { tableReferences: formulaTableReferences });
		expect(quiet.result({ from: 0, instr }, paragraph)).toBeUndefined();
		const loud = computedFields(doc, { errors: true, tableReferences: formulaTableReferences });
		expect(loud.result({ from: 0, instr }, paragraph)).toEqual({
			text: '!Undefined Bookmark, MISSING',
			bold: true,
		});
	});

	it('keeps the saved result for a bookmark in a header, a footer or a note', () => {
		const instr = '= Missing + 1';
		const paragraph = formula('f', instr).paragraphs[0] as Paragraph;
		const marked = [
			{ type: 'paragraph', id: 'm', bookmarks: ['Missing'], runs: [{ text: '41' }] },
		] as Paragraph[];
		const result = (extra: object) =>
			computedFields({ ...model(), blocks: [paragraph], ...extra } as DocumentModel, {
				errors: true,
				tableReferences: formulaTableReferences,
			}).result({ from: 0, instr }, paragraph);
		expect(result({})?.text).toBe('!Undefined Bookmark, MISSING');
		expect(result({ sections: [{ headers: { default: { blocks: marked } } }] })).toBeUndefined();
		expect(result({ sections: [{ footers: { first: { blocks: marked } } }] })).toBeUndefined();
		expect(result({ footnotes: [{ id: '1', blocks: marked }] })).toBeUndefined();
		expect(result({ endnotes: [{ id: '1', blocks: marked }] })).toBeUndefined();
	});
});
