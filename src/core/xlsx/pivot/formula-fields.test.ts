import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { pivotGrid } from './aggregate';
import { compilePivotFormula, pivotFormulaValue } from './formula-fields';

// Workbooks saved by Excel 16 (generate-excel-pivot-calculated.ps1): Category on rows over
// Category, Region, Amount, Quantity, Unit Price and Returns, with calculated fields added through
// PivotTable.CalculatedFields. Admission requires the computed report to equal Excel's cells.
const fixture = (name: string) =>
	readFileSync(new URL(`../__fixtures__/excel-pivot-${name}.xlsx`, import.meta.url));

const parts = async (bytes: Uint8Array) => {
	const zip = await JSZip.loadAsync(bytes);
	const table = await zip.file('xl/pivotTables/pivotTable1.xml')!.async('string');
	const cacheName = Object.keys(zip.files).find((n) => /pivotCacheDefinition\d+\.xml$/.test(n))!;
	const cache = await zip.file(cacheName)!.async('string');
	return {
		ref: /<location ref="([^"]+)"/.exec(table)?.[1],
		calculated: cache.match(/<cacheField [^>]*formula="[^"]*"[^>]*\/>/g),
		dataFields: table
			.match(/<dataFields .*?<\/dataFields>/)?.[0]
			.replace(/ baseField="0" baseItem="0"| subtotal="sum"/g, ''),
		axes: table
			.slice(table.indexOf('<rowFields'), table.indexOf('<dataFields'))
			.replaceAll('<x v="0"/>', '<x/>'),
		fieldCount: /<pivotFields count="(\d+)"/.exec(table)?.[1],
	};
};

const CASES: [string, { name: string; formula: string }[], unknown[]][] = [
	[
		'calc-ratio',
		[
			{ name: 'Ratio', formula: 'Amount/Quantity' },
			{ name: 'Bonus', formula: 'IF(Amount>20,Amount*0.1,0)' },
		],
		['Grand Total', 87, 87 / 21, 8.7],
	],
	[
		'calc-spaces',
		[{ name: 'Line Total', formula: "'Unit Price'*Quantity" }],
		['Grand Total', 87, 257.25],
	],
	['calc-div0', [{ name: 'Per Unit', formula: 'Amount/Returns' }], ['Grand Total', 87, 21.75]],
	[
		'calc-columns',
		[{ name: 'Margin', formula: 'Amount-Quantity*2' }],
		['Grand Total', 22, -2, 65, 47, 87, 45],
	],
	[
		'calc-hidden',
		[
			{ name: 'Tax', formula: 'Amount*0.2' },
			{ name: 'Net', formula: 'Amount-Tax' },
		],
		['Grand Total', 87, 69.6],
	],
];

describe('calculated fields saved by Excel', () => {
	it.each(CASES)(
		'imports %s, matches Excel and refreshes to the same parts',
		async (name, fields, total) => {
			const bytes = fixture(name);
			const wb = await loadXlsx(bytes);
			expect(wb.warnings).toEqual([]);
			const pivot = wb.sheets[0]!.pivotTables![0]!;
			expect(pivot.formulaFields).toEqual(fields);
			expect(pivot.calculatedField).toBeUndefined();
			const last = pivotGrid(pivot).values.at(-1)!;
			expect(last.map((v) => (typeof v === 'number' ? Number(v.toFixed(9)) : v))).toEqual(
				total.map((v) => (typeof v === 'number' ? Number(v.toFixed(9)) : v)),
			);
			const original = await JSZip.loadAsync(bytes);
			const saved = await JSZip.loadAsync(await saveXlsx(wb));
			for (const part of [
				'xl/pivotTables/pivotTable1.xml',
				'xl/pivotCache/pivotCacheDefinition1.xml',
			])
				expect(await saved.file(part)!.async('string'), part).toBe(
					await original.file(part)!.async('string'),
				);
			const before = await parts(bytes);
			createEditSession(wb).refreshPivotTable(0, pivot.name);
			const out = await saveXlsx(wb);
			expect(await parts(out)).toEqual(before);
			const reloaded = await loadXlsx(out);
			expect(reloaded.warnings).toEqual([]);
			const again = reloaded.sheets[0]!.pivotTables![0]!;
			expect(again.formulaFields).toEqual(fields);
			expect(pivotGrid(again).values).toEqual(pivotGrid(pivot).values);
		},
	);

	it('shows #DIV/0! where the divisor sums to zero, as Excel does', async () => {
		const pivot = (await loadXlsx(fixture('calc-div0'))).sheets[0]!.pivotTables![0]!;
		expect(pivotGrid(pivot).values.find((line) => line[0] === 'Veg')).toEqual([
			'Veg',
			20,
			{ error: '#DIV/0!' },
		]);
	});

	it('evaluates an empty intersection with zero totals', async () => {
		const pivot = (await loadXlsx(fixture('calc-columns'))).sheets[0]!.pivotTables![0]!;
		// Nuts has no East records: Sum of Amount is blank, Margin is 0 - 0 * 2.
		expect(pivotGrid(pivot).values.find((line) => line[0] === 'Nuts')).toEqual([
			'Nuts',
			null,
			0,
			30,
			28,
			30,
			28,
		]);
	});

	it('adds, edits and removes a calculated field with its value field', async () => {
		const wb = await loadXlsx(fixture('calc-hidden'));
		const session = createEditSession(wb);
		const current = () => wb.sheets[0]!.pivotTables![0]!;
		session.updatePivotTable(0, current().name, {
			formulaFields: [
				...current().formulaFields!,
				{ name: 'Avg Price', formula: "Amount/'Quantity'" },
			],
			additionalValues: [
				...(current().additionalValues ?? []),
				{ field: 'Avg Price', caption: 'Sum of Avg Price' },
			],
		});
		const total = pivotGrid(current()).values.at(-1)!;
		expect(total.at(-1)).toBeCloseTo(87 / 21, 12);
		const reloaded = (await loadXlsx(await saveXlsx(wb))).sheets[0]!.pivotTables![0]!;
		expect(reloaded.formulaFields?.map(({ name }) => name)).toEqual(['Tax', 'Net', 'Avg Price']);
		expect(pivotGrid(reloaded).values).toEqual(pivotGrid(current()).values);
		session.updatePivotTable(0, current().name, {
			formulaFields: current().formulaFields!.filter(({ name }) => name !== 'Avg Price'),
		});
		expect(current().additionalValues?.map(({ field }) => field)).toEqual(['Net']);
		expect(() =>
			session.updatePivotTable(0, current().name, {
				formulaFields: [{ name: 'Loop', formula: 'Loop+1' }],
			}),
		).toThrow();
		expect(() =>
			session.updatePivotTable(0, current().name, {
				formulaFields: [{ name: 'Cell', formula: 'A1*2' }],
			}),
		).toThrow(/formula/);
	});

	it('keeps calculated items preserved and reports them', async () => {
		const wb = await loadXlsx(fixture('calc-item'));
		expect(wb.sheets[0]!.pivotTables).toBeUndefined();
		expect(wb.warnings).toHaveLength(1);
		const original = await JSZip.loadAsync(fixture('calc-item'));
		const saved = await JSZip.loadAsync(await saveXlsx(wb));
		expect(await saved.file('xl/pivotCache/pivotCacheDefinition1.xml')!.async('string')).toBe(
			await original.file('xl/pivotCache/pivotCacheDefinition1.xml')!.async('string'),
		);
	});
});

describe('calculated field formulas', () => {
	const fields = ['Amount', 'Quantity', 'Unit Price'];
	const pivot = {
		fields,
		formulaFields: [
			{ name: 'Price', formula: "'Unit Price'*2" },
			{ name: 'Mixed', formula: 'IF(Quantity=0,"none",Price+Amount)' },
			{ name: "It's", formula: "'Unit Price'+1" },
		],
	};
	const records = [
		[10, 2, 1.5],
		[20, 3, 'n/a'],
	];

	it('reads quoted names, other calculated fields and string literals', () => {
		expect(pivotFormulaValue(pivot, records, 'Price')).toBe(3);
		expect(pivotFormulaValue(pivot, records, 'Mixed')).toBe(33);
		expect(pivotFormulaValue(pivot, [], 'Mixed')).toBe('none');
		expect(pivotFormulaValue(pivot, records, "It's")).toBe(2.5);
	});

	it('refuses what Excel cannot store in a calculated field', () => {
		const names = [...fields, 'Price'];
		expect(compilePivotFormula('Amount*2', names)).not.toBeNull();
		expect(compilePivotFormula("='It''s'*2", ["It's"])).not.toBeNull();
		expect(compilePivotFormula('A1*2', names)).toBeNull();
		expect(compilePivotFormula('Missing*2', names)).toBeNull();
		expect(compilePivotFormula('Sheet1!Amount', names)).toBeNull();
		expect(compilePivotFormula('LAMBDA(x,x)(Amount)', names)).toBeNull();
		expect(compilePivotFormula("'Unit Price", names)).toBeNull();
		expect(compilePivotFormula('"open', names)).toBeNull();
	});
});
