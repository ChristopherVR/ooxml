import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { pivotGrid } from './aggregate';
import { compileCalculatedItem } from './calculated-item-formula';

// Workbooks saved by Excel 16 (generate-excel-pivot-calculated.ps1): Category and Region over
// Amount, with calculated items added through PivotField.CalculatedItems. Admission requires the
// computed report to equal Excel's cached cells, so loading without a warning is the first check.
const fixture = (name: string) =>
	readFileSync(new URL(`../__fixtures__/excel-pivot-${name}.xlsx`, import.meta.url));

/** The parts of the cache and table that carry calculated items, as Excel wrote them. */
const parts = async (bytes: Uint8Array) => {
	const zip = await JSZip.loadAsync(bytes);
	const read = (pattern: RegExp) =>
		zip.file(Object.keys(zip.files).find((name) => pattern.test(name))!)!.async('string');
	const table = await read(/pivotTables\/pivotTable\d+\.xml$/);
	const cache = await read(/pivotCacheDefinition\d+\.xml$/);
	return {
		calculated: /<calculatedItems.*?<\/calculatedItems>/.exec(cache)?.[0],
		shared: cache.match(/<s v="[^"]*"(?: f="1")?\/>/g),
		items: table.match(/<items .*?<\/items>/g),
		rowItems: /<rowItems.*?<\/rowItems>/.exec(table)?.[0],
		colItems: /<colItems.*?<\/colItems>/.exec(table)?.[0],
		ref: /<location ref="([^"]+)"/.exec(table)?.[1],
	};
};

const BOTH = [{ field: 'Region', name: 'Both', formula: 'Region[East]+Region[West]' }];
const CASES: [string, unknown[], unknown[]][] = [
	['calc-item', BOTH, ['Grand Total', 22, 65, 87, 174]],
	[
		'calc-item-rows',
		[{ field: 'Region', name: 'Twice', formula: 'Region[West]*2' }],
		['Grand Total', 77, 90, 50, 217],
	],
	[
		'calc-item-category',
		[{ field: 'Category', name: 'Produce', formula: 'Category[Fruit]+Category[Veg]' }],
		['Grand Total', 44, 100, 144],
	],
	['calc-item-subtotal', BOTH, ['Grand Total', null, 174]],
	['calc-item-hidden', BOTH, ['Grand Total', 65, 87, 152]],
	[
		'calc-item-chain',
		[
			{ field: 'Region', name: 'East West', formula: 'Region[East]+Region[West]' },
			{ field: 'Region', name: 'Double', formula: "Region['East West']*2" },
		],
		['Grand Total', 22, 65, 87, 174, 348],
	],
	[
		'calc-item-product',
		[{ field: 'Region', name: 'Product', formula: 'Region[East]*Region[West]' }],
		// Totals add the item's cells (340 + 0 + 75), not the product of the totals.
		['Grand Total', 22, 65, 415, 502],
	],
	[
		'calc-item-ratio',
		[{ field: 'Region', name: 'Ratio', formula: 'Region[West]/Region[East]' }],
		['Grand Total', 22, 65, { error: '#DIV/0!' }, { error: '#DIV/0!' }],
	],
	// Off the axes the item adds nothing.
	['calc-item-off-axis', BOTH, ['Grand Total', 87]],
];

describe('calculated items saved by Excel', () => {
	it.each(CASES)(
		'imports %s, matches Excel and refreshes to the same parts',
		async (name, items, total) => {
			const bytes = fixture(name);
			const wb = await loadXlsx(bytes);
			expect(wb.warnings).toEqual([]);
			const pivot = wb.sheets[0]!.pivotTables![0]!;
			expect(pivot.calculatedItems).toEqual(items);
			expect(pivotGrid(pivot).values.at(-1)).toEqual(total);
			// Untouched, the parts stay verbatim.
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
			const values = pivotGrid(pivot).values;
			createEditSession(wb).refreshPivotTable(0, pivot.name);
			expect(pivotGrid(wb.sheets[0]!.pivotTables![0]!).values).toEqual(values);
			const out = await saveXlsx(wb);
			expect(await parts(out)).toEqual(before);
			const reloaded = await loadXlsx(out);
			expect(reloaded.warnings).toEqual([]);
			const again = reloaded.sheets[0]!.pivotTables![0]!;
			expect(again.calculatedItems).toEqual(items);
			expect(pivotGrid(again).values).toEqual(values);
		},
	);

	it('evaluates a missing item as zero in each cell', async () => {
		const pivot = (await loadXlsx(fixture('calc-item'))).sheets[0]!.pivotTables![0]!;
		// Nuts has no East records: Both is 0 + 30.
		expect(pivotGrid(pivot).values.find((line) => line[0] === 'Nuts')).toEqual([
			'Nuts',
			null,
			30,
			30,
			60,
		]);
	});

	it('adds, changes and removes calculated items', async () => {
		const wb = await loadXlsx(fixture('calc-item'));
		const session = createEditSession(wb);
		const current = () => wb.sheets[0]!.pivotTables![0]!;
		const last = () => pivotGrid(current()).values.at(-1);
		// Typed as in Excel's dialog: bare item names, stored qualified.
		session.updatePivotTable(0, current().name, {
			calculatedItems: [
				...current().calculatedItems!,
				{ field: 'Region', name: 'Gap', formula: '=West-East' },
			],
		});
		expect(current().calculatedItems![1]).toEqual({
			field: 'Region',
			name: 'Gap',
			formula: 'Region[West]-Region[East]',
		});
		expect(last()).toEqual(['Grand Total', 22, 65, 87, 43, 217]);
		session.updatePivotTable(0, current().name, {
			calculatedItems: [
				{ field: 'Region', name: 'Both', formula: "'East'*2" },
				{ field: 'Region', name: 'Gap', formula: 'Region[West]-Both' },
			],
		});
		expect(current().calculatedItems!.map(({ formula }) => formula)).toEqual([
			'Region[East]*2',
			'Region[West]-Region[Both]',
		]);
		expect(last()).toEqual(['Grand Total', 22, 65, 44, 21, 152]);
		const reloaded = (await loadXlsx(await saveXlsx(wb))).sheets[0]!.pivotTables![0]!;
		expect(reloaded.calculatedItems).toEqual(current().calculatedItems);
		expect(pivotGrid(reloaded).values).toEqual(pivotGrid(current()).values);
		session.updatePivotTable(0, current().name, { calculatedItems: [] });
		expect(current().calculatedItems).toBeUndefined();
		expect(last()).toEqual(['Grand Total', 22, 65, 87]);
		const plain = await JSZip.loadAsync(await saveXlsx(wb));
		const cache = await plain
			.file(Object.keys(plain.files).find((name) => /pivotCacheDefinition\d+\.xml$/.test(name))!)!
			.async('string');
		expect(cache).not.toContain('calculatedItem');
		expect(cache).not.toContain('f="1"');
	});

	it('hides a calculated item like any other item', async () => {
		const wb = await loadXlsx(fixture('calc-item'));
		const pivot = wb.sheets[0]!.pivotTables![0]!;
		createEditSession(wb).updatePivotTable(0, pivot.name, {
			itemFilters: [{ field: 'Region', hidden: ['Both'] }],
		});
		expect(pivotGrid(wb.sheets[0]!.pivotTables![0]!).values.at(-1)).toEqual([
			'Grand Total',
			22,
			65,
			87,
		]);
	});

	// Excel computes the numbers of this test and the next from the same items
	// (`excel-pivot-items-both-mix-gap.xlsx` and its neighbours, `options.test.ts`).
	it('lets the last formula in solve order decide where items of two fields cross', async () => {
		const wb = await loadXlsx(fixture('calc-item'));
		const session = createEditSession(wb);
		const current = () => wb.sheets[0]!.pivotTables![0]!;
		const mix = { field: 'Category', name: 'Mix', formula: 'Category[Fruit]*Category[Veg]' };
		const gap = { field: 'Region', name: 'Gap', formula: 'Region[West]-Region[East]' };
		const row = (name: string) => pivotGrid(current()).values.find((line) => line[0] === name);
		// Fruit is 17 East and 20 West, Veg 5 and 15, Nuts 30 West.
		session.updatePivotTable(0, current().name, { calculatedItems: [...BOTH, mix, gap] });
		// Mix follows Both (37 * 20) and Gap follows Mix (300 - 85).
		expect(row('Mix')).toEqual(['Mix', 85, 300, 740, 215, 1340]);
		expect(row('Grand Total')).toEqual(['Grand Total', 107, 365, 827, 258, 1557]);
		const reloaded = await loadXlsx(await saveXlsx(wb));
		expect(reloaded.warnings).toEqual([]);
		expect(reloaded.sheets[0]!.pivotTables![0]!.calculatedItems).toEqual([...BOTH, mix, gap]);
		expect(pivotGrid(reloaded.sheets[0]!.pivotTables![0]!).values).toEqual(
			pivotGrid(current()).values,
		);
		session.updatePivotTable(0, current().name, { calculatedItems: [...BOTH, gap, mix] });
		// Now Mix is last: (20 - 17) * (15 - 5).
		expect(row('Mix')).toEqual(['Mix', 85, 300, 740, 30, 1155]);
		// A later item of the field reads the results of an earlier run.
		const twice = { field: 'Region', name: 'Twice', formula: 'Region[Both]*2' };
		session.updatePivotTable(0, current().name, { calculatedItems: [...BOTH, mix, twice] });
		expect(row('Mix')).toEqual(['Mix', 85, 300, 740, 1480, 2605]);
	});

	it('hides a calculated item only after the other field read it', async () => {
		const wb = await loadXlsx(fixture('calc-item'));
		const session = createEditSession(wb);
		const pivot = wb.sheets[0]!.pivotTables![0]!;
		session.updatePivotTable(0, pivot.name, {
			calculatedItems: [
				...BOTH,
				{ field: 'Category', name: 'Mix', formula: 'Category[Fruit]*Category[Veg]' },
			],
			itemFilters: [
				{ field: 'Region', hidden: ['Both'] },
				{ field: 'Category', hidden: ['Fruit'] },
			],
		});
		expect(pivotGrid(wb.sheets[0]!.pivotTables![0]!).values.slice(-4)).toEqual([
			['Nuts', null, 30, 30],
			['Veg', 5, 15, 20],
			['Mix', 85, 300, 385],
			['Grand Total', 90, 345, 435],
		]);
	});

	it('keeps the summary functions of a report with calculated items', async () => {
		const wb = await loadXlsx(fixture('calc-item'));
		const session = createEditSession(wb);
		const current = () => wb.sheets[0]!.pivotTables![0]!;
		const name = current().name;
		const refused = /can only add value fields that use Sum/;
		expect(() => session.updatePivotTable(0, name, { aggregate: 'average' })).toThrow(refused);
		expect(() =>
			session.updatePivotTable(0, name, {
				additionalValues: [{ field: 'Quantity', aggregate: 'count' }],
			}),
		).toThrow(refused);
		expect(current().aggregate).toBe('sum');
		session.updatePivotTable(0, name, { additionalValues: [{ field: 'Quantity' }] });
		expect(current().additionalValues).toHaveLength(1);
		// Without calculated items every function is available, and then items are refused.
		session.updatePivotTable(0, name, { calculatedItems: [], additionalValues: [] });
		session.updatePivotTable(0, name, { aggregate: 'count' });
		expect(() => session.updatePivotTable(0, name, { calculatedItems: BOTH })).toThrow(refused);
	});

	it('refuses items Excel could not store or compute', async () => {
		const wb = await loadXlsx(fixture('calc-item'));
		const session = createEditSession(wb);
		const name = wb.sheets[0]!.pivotTables![0]!.name;
		const set =
			(formula: string, item = 'New', field = 'Region') =>
			() =>
				session.updatePivotTable(0, name, {
					calculatedItems: [...BOTH, { field, name: item, formula }],
				});
		expect(set('Missing*2')).toThrow(/formula/);
		expect(set('Region[North]*2')).toThrow(/formula/);
		expect(set('Category[Fruit]*2')).toThrow(/formula/);
		expect(set('A1*2')).toThrow(/formula/);
		expect(set('East*2', 'West')).toThrow(/unique/);
		expect(set('New+1')).toThrow(/itself/);
		// Items of another field are not in scope, even when that field has calculated items.
		expect(set('East*2', 'New', 'Category')).toThrow(/formula/);
		expect(set('1', 'New', 'Missing')).toThrow(/ungrouped source field/);
		expect(wb.sheets[0]!.pivotTables![0]!.calculatedItems).toEqual(BOTH);
	});
});

describe('calculated item formulas', () => {
	const items = ['East', 'West', 'North East'];

	it('reads qualified, quoted and bare item references', () => {
		const compile = (formula: string) => compileCalculatedItem(formula, 'Region', items);
		expect(compile('=East+West')?.canonical).toBe('Region[East]+Region[West]');
		expect(compile("'North East'*2")?.canonical).toBe("Region['North East']*2");
		expect(compile("'Region'[East]/2")?.canonical).toBe('Region[East]/2');
		expect(compile("Region['North East']-1.5E1")?.canonical).toBe("Region['North East']-1.5E1");
		expect(compile('IF(East>0,"East",West)')?.canonical).toBe(
			'IF(Region[East]>0,"East",Region[West])',
		);
		expect(compileCalculatedItem("'Sales Region'['It''s']", 'Sales Region', [])?.canonical).toBe(
			"'Sales Region'['It''s']",
		);
	});

	it('refuses other fields, positions, cells and unknown names', () => {
		const compile = (formula: string) => compileCalculatedItem(formula, 'Region', items);
		expect(compile('Category[Fruit]')).toBeNull();
		expect(compile('Region[-1]')).toBeNull();
		expect(compile('A1+East')).toBeNull();
		expect(compile('Unknown*2')).toBeNull();
		expect(compile('Sheet1!East')).toBeNull();
		expect(compile('Region[East')).toBeNull();
		expect(compile("'East")).toBeNull();
		expect(compile('')).toBeNull();
	});
});
