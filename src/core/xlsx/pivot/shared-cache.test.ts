import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { pivotGrid } from './aggregate';

// Excel 16 (generate-excel-pivot-calculated.ps1, shared-cache cases): CalcPivot (Category, Sum of
// Amount) and RegionPivot (Region, Sum of Quantity) built from one PivotCache, on one sheet or two.
const fixture = (name: string) =>
	readFileSync(new URL(`../__fixtures__/excel-pivot-${name}.xlsx`, import.meta.url));

const pivots = (wb: Awaited<ReturnType<typeof loadXlsx>>) =>
	wb.sheets
		.flatMap((sheet) => sheet.pivotTables ?? [])
		.sort((a, b) => a.name.localeCompare(b.name));

const cacheLinks = async (bytes: Uint8Array) => {
	const zip = await JSZip.loadAsync(bytes);
	const book = await zip.file('xl/workbook.xml')!.async('string');
	const targets: string[] = [];
	for (const name of Object.keys(zip.files).filter((n) => /pivotTables\/_rels\/.*\.rels$/.test(n)))
		targets.push(/Target="([^"]+)"/.exec(await zip.file(name)!.async('string'))![1]!);
	return {
		caches: (book.match(/<pivotCache /g) ?? []).length,
		definitions: Object.keys(zip.files).filter((n) => /pivotCacheDefinition\d+\.xml$/.test(n))
			.length,
		targets: new Set(targets).size,
		tables: targets.length,
	};
};

describe('PivotTables sharing one cache', () => {
	it.each(['shared-cache', 'shared-cache-sheets'])(
		'imports both reports of %s and keeps the cache shared',
		async (name) => {
			const bytes = fixture(name);
			const wb = await loadXlsx(bytes);
			expect(wb.warnings).toEqual([]);
			const [first, second] = pivots(wb);
			expect([first?.name, second?.name]).toEqual(['CalcPivot', 'RegionPivot']);
			expect(first!.cacheId).toBe(second!.cacheId);
			expect(pivotGrid(second!).values.at(-1)).toEqual(['Grand Total', 21]);
			expect(await cacheLinks(await saveXlsx(wb))).toEqual({
				caches: 1,
				definitions: 1,
				targets: 1,
				tables: 2,
			});
		},
	);

	it('refreshes every report on the cache once, undoes them together and saves one cache', async () => {
		const wb = await loadXlsx(fixture('shared-cache-sheets'));
		const session = createEditSession(wb);
		const data = wb.sheets.findIndex((sheet) => sheet.name === 'Data');
		session.setCellInput(data, 1, 2, '110');
		session.setCellInput(data, 1, 3, '102');
		const [first, second] = pivots(wb);
		const sheetOf = (name: string) =>
			wb.sheets.findIndex((sheet) => sheet.pivotTables?.some((pivot) => pivot.name === name));
		session.refreshPivotTable(sheetOf('CalcPivot'), first!.name);
		const totals = () => pivots(wb).map((pivot) => pivotGrid(pivot).values.at(-1));
		expect(totals()).toEqual([
			['Grand Total', 187],
			['Grand Total', 121],
		]);
		expect(pivots(wb).every((pivot) => pivot.dirty)).toBe(true);
		const out = await saveXlsx(wb);
		expect(await cacheLinks(out)).toEqual({ caches: 1, definitions: 1, targets: 1, tables: 2 });
		const reloaded = await loadXlsx(out);
		expect(reloaded.warnings).toEqual([]);
		expect(pivots(reloaded).map((pivot) => pivotGrid(pivot).values.at(-1))).toEqual(totals());
		session.undo();
		expect(totals()).toEqual([
			['Grand Total', 87],
			['Grand Total', 21],
		]);
		expect(second!.name).toBe('RegionPivot');
	});

	// A calculated field belongs to the cache, as in Excel: the other report keeps the cache and
	// gains the field, without the new measure.
	it('shares a calculated field added to one report with the cache', async () => {
		const wb = await loadXlsx(fixture('shared-cache'));
		const session = createEditSession(wb);
		const [first] = pivots(wb);
		session.refreshPivotTable(0, first!.name);
		session.updatePivotTable(0, first!.name, {
			formulaFields: [{ name: 'Double', formula: 'Amount*2' }],
			additionalValues: [{ field: 'Double', caption: 'Sum of Double' }],
		});
		const second = pivots(wb)[1]!;
		expect(second.formulaFields).toEqual([{ name: 'Double', formula: 'Amount*2' }]);
		expect(second.additionalValues ?? []).toEqual([]);
		const out = await saveXlsx(wb);
		expect(await cacheLinks(out)).toEqual({ caches: 1, definitions: 1, targets: 1, tables: 2 });
		const reloaded = await loadXlsx(out);
		expect(reloaded.warnings).toEqual([]);
		expect(pivotGrid(pivots(reloaded)[0]!).values.at(-1)).toEqual(['Grand Total', 87, 174]);
		expect(pivotGrid(pivots(reloaded)[1]!).values.at(-1)).toEqual(pivotGrid(second).values.at(-1));
	});
});
