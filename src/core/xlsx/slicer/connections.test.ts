import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import { slicerConnections } from '../edit/slicer-connections';
import type { Workbook } from '../model';
import { pivotGrid } from '../pivot/aggregate';
import { loadXlsx } from '../read/index';
import { saveXlsx } from '../write/index';
import { slicerItems } from './items';

// Excel 16 (generate-excel-pivot-connections.ps1): CatPivot (Category, Sum of Amount) and
// RegionPivot (Region, Sum of Quantity) on one PivotCache. slicer-both: a Category slicer
// connected to both reports, Veg cleared. slicer-one: a Region slicer on CatPivot only, West
// cleared. The evidence records what Excel shows after the same slicer changes.
const fixture = (name: string) =>
	readFileSync(new URL(`../__fixtures__/excel-pivot-${name}.xlsx`, import.meta.url));
const evidence = JSON.parse(
	readFileSync(
		new URL('../__fixtures__/native-pivot-connections-evidence.json', import.meta.url),
		'utf8',
	),
) as Record<string, Record<string, unknown[][]>>;

const grid = (wb: Workbook, name: string) =>
	pivotGrid(wb.sheets.flatMap((sheet) => sheet.pivotTables ?? []).find((p) => p.name === name)!)
		.values;
const grids = (wb: Workbook) => ({
	CatPivot: grid(wb, 'CatPivot'),
	RegionPivot: grid(wb, 'RegionPivot'),
});
const parts = async (bytes: Uint8Array) => {
	const zip = await JSZip.loadAsync(bytes);
	const text = (name: string) => zip.file(name)!.async('string');
	const names = Object.keys(zip.files);
	const definitions = names.filter((n) => /pivotCacheDefinition\d+\.xml$/.test(n));
	return {
		slicerCache: await text('xl/slicerCaches/slicerCache1.xml'),
		definitions: await Promise.all(definitions.map(text)),
	};
};
const connected = (xml: string) =>
	[...xml.matchAll(/<pivotTable tabId="(\d+)" name="([^"]+)"\/>/g)].map((m) => m[2]);

describe('one slicer connected to several PivotTables (Report Connections)', () => {
	it('loads a slicer that filters two reports on one cache', async () => {
		const wb = await loadXlsx(fixture('slicer-both'));
		expect(wb.warnings).toEqual([]);
		const cache = wb.slicers!.caches[0]!;
		expect(cache.source).toMatchObject({
			kind: 'pivot',
			pivots: [
				{ tabId: 2, name: 'CatPivot' },
				{ tabId: 2, name: 'RegionPivot' },
			],
		});
		expect(slicerConnections(wb, cache.name)).toEqual([
			{ sheet: 0, name: 'CatPivot', sheetName: 'Summary', connected: true },
			{ sheet: 0, name: 'RegionPivot', sheetName: 'Summary', connected: true },
		]);
		expect(
			slicerItems(wb, cache)
				.filter((item) => item.selected)
				.map((item) => item.label),
		).toEqual(['Fruit', 'Nuts']);
	});

	it('filters every connected report as Excel does, undoes in one step and saves', async () => {
		const wb = await loadXlsx(fixture('slicer-both'));
		const before = grids(wb);
		const session = createEditSession(wb);
		const cache = wb.slicers!.caches[0]!.name;
		const nuts = slicerItems(wb, wb.slicers!.caches[0]!).find((i) => i.label === 'Nuts')!.key;
		session.setSlicerSelection(cache, [nuts]);
		expect(grids(wb)).toEqual(evidence['slicer-both:nuts']);
		const out = await saveXlsx(wb);
		const saved = await parts(out);
		expect(connected(saved.slicerCache)).toEqual(['CatPivot', 'RegionPivot']);
		expect(saved.definitions).toHaveLength(1);
		const reloaded = await loadXlsx(out);
		expect(reloaded.warnings).toEqual([]);
		expect(grids(reloaded)).toEqual(evidence['slicer-both:nuts']);
		session.undo();
		expect(grids(wb)).toEqual(before);
	});

	it('clears the selection from a disconnected report, as Excel does', async () => {
		const wb = await loadXlsx(fixture('slicer-both'));
		const session = createEditSession(wb);
		const cache = wb.slicers!.caches[0]!.name;
		const nuts = slicerItems(wb, wb.slicers!.caches[0]!).find((i) => i.label === 'Nuts')!.key;
		session.setSlicerSelection(cache, [nuts]);
		session.setSlicerConnections(cache, [{ sheet: 0, name: 'CatPivot' }]);
		expect(grids(wb)).toEqual(evidence['slicer-both:disconnect']);
		expect(slicerConnections(wb, cache).map((entry) => entry.connected)).toEqual([true, false]);
		const out = await saveXlsx(wb);
		expect(connected((await parts(out)).slicerCache)).toEqual(['CatPivot']);
		const reloaded = await loadXlsx(out);
		expect(reloaded.warnings).toEqual([]);
		expect(grids(reloaded)).toEqual(evidence['slicer-both:disconnect']);
		session.undo();
		expect(grids(wb)).toEqual(evidence['slicer-both:nuts']);
		expect(wb.slicers!.caches[0]!.source).toMatchObject({ pivots: [{}, {}] });
	});

	it('applies the selection to a newly connected report, as Excel does', async () => {
		const wb = await loadXlsx(fixture('slicer-one'));
		expect(wb.warnings).toEqual([]);
		const session = createEditSession(wb);
		const cache = wb.slicers!.caches[0]!.name;
		expect(slicerConnections(wb, cache).map((entry) => [entry.name, entry.connected])).toEqual([
			['CatPivot', true],
			['RegionPivot', false],
		]);
		session.setSlicerConnections(cache, [
			{ sheet: 0, name: 'CatPivot' },
			{ sheet: 0, name: 'RegionPivot' },
		]);
		expect(grids(wb)).toEqual(evidence['slicer-one:connect']);
		const out = await saveXlsx(wb);
		const saved = await parts(out);
		expect(connected(saved.slicerCache)).toEqual(['CatPivot', 'RegionPivot']);
		expect(saved.definitions).toHaveLength(1);
		const reloaded = await loadXlsx(out);
		expect(reloaded.warnings).toEqual([]);
		expect(grids(reloaded)).toEqual(evidence['slicer-one:connect']);
	});

	it('refuses connections outside the cache and an empty list', async () => {
		const wb = await loadXlsx(fixture('slicer-one'));
		const session = createEditSession(wb);
		const cache = wb.slicers!.caches[0]!.name;
		expect(() => session.setSlicerConnections(cache, [])).toThrow(
			'Connect the slicer to at least one PivotTable.',
		);
		expect(() => session.setSlicerConnections(cache, [{ sheet: 1, name: 'CatPivot' }])).toThrow(
			'Choose PivotTables built on the data of the slicer.',
		);
	});

	it('keeps a shared cache and its slicer identity when one report changes', async () => {
		const wb = await loadXlsx(fixture('slicer-one'));
		const session = createEditSession(wb);
		const cache = wb.slicers!.caches[0]!;
		const east = slicerItems(wb, cache).find((i) => i.label === 'East')!.key;
		const west = slicerItems(wb, cache).find((i) => i.label === 'West')!.key;
		session.setSlicerSelection(cache.name, [east, west]);
		const saved = await parts(await saveXlsx(wb));
		expect(saved.definitions).toHaveLength(1);
		expect(saved.definitions[0]).toContain('pivotCacheId=');
	});

	// A calculated field belongs to the pivot cache, so it reaches every report on it and the
	// cache, with its slicer identity, stays whole.
	it('keeps the cache whole when an unconnected report gains a calculated field', async () => {
		const wb = await loadXlsx(fixture('slicer-one'));
		const session = createEditSession(wb);
		session.updatePivotTable(0, 'RegionPivot', {
			formulaFields: [{ name: 'Twice', formula: 'Quantity*2' }],
			additionalValues: [{ field: 'Twice', caption: 'Sum of Twice' }],
		});
		const out = await saveXlsx(wb);
		const saved = await parts(out);
		expect(saved.definitions).toHaveLength(1);
		expect(saved.definitions[0]).toContain('pivotCacheId=');
		expect(saved.definitions[0]).toContain('formula="Quantity*2"');
		const reloaded = await loadXlsx(out);
		expect(reloaded.warnings).toEqual([]);
		expect(reloaded.slicers!.caches).toHaveLength(1);
	});

	it('keeps the slicer on the other reports when one connected report is deleted', async () => {
		const wb = await loadXlsx(fixture('slicer-both'));
		const session = createEditSession(wb);
		session.deletePivotTable(0, 'RegionPivot');
		expect(wb.slicers!.slicers).toHaveLength(1);
		expect(wb.slicers!.caches[0]!.source).toMatchObject({ pivots: [{ name: 'CatPivot' }] });
		const out = await saveXlsx(wb);
		expect(connected((await parts(out)).slicerCache)).toEqual(['CatPivot']);
		expect((await loadXlsx(out)).warnings).toEqual([]);
	});

	it('keeps a slicer shared by reports whose cache gains a calculated field', async () => {
		const wb = await loadXlsx(fixture('slicer-both'));
		const session = createEditSession(wb);
		session.updatePivotTable(0, 'CatPivot', {
			formulaFields: [{ name: 'Twice', formula: 'Amount*2' }],
			additionalValues: [{ field: 'Twice', caption: 'Sum of Twice' }],
		});
		const out = await saveXlsx(wb);
		const saved = await parts(out);
		expect(saved.definitions).toHaveLength(1);
		expect(connected(saved.slicerCache).sort()).toEqual(['CatPivot', 'RegionPivot']);
		expect((await loadXlsx(out)).warnings).toEqual([]);
	});
});
