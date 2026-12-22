// Duplicate Sheet gives the copy its own slicers, timelines, chart parts and
// code name, so the live workbook equals what a save and reload gives, whatever the restart history.
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { parseRange } from '../address';
import type { Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { slicerTarget } from '../slicer/items';
import { createWorkbook } from '../workbook';
import { HEAD, miniPackage, ws } from '../write/mini-package-fixtures';
import { saveXlsx } from '../write/index';
import { createEditSession } from './session';

const fixture = (name: string) =>
	readFileSync(new URL(`../__fixtures__/${name}.xlsx`, import.meta.url));
const R = (ref: string) => parseRange(ref)!;
const reload = async (wb: Workbook) => loadXlsx(await saveXlsx(wb));

/** What a user sees of the slicers and timelines: per sheet the frames, and what each one filters. */

/** The slicers and timelines that have a cache and a frame on some sheet (what a save keeps). */
function framedSlicers(wb: Workbook): string[] {
	const book = wb.slicers;
	if (!book) return [];
	const framed = new Set<string>();
	for (const sheet of wb.sheets)
		for (const drawing of sheet.drawings)
			if (drawing.kind === 'slicer' || drawing.kind === 'timeline') framed.add(drawing.name);
	return [
		...book.slicers.filter(
			(s) => framed.has(s.name) && book.caches.some((cache) => cache.name === s.cache),
		),
		...book.timelines.filter(
			(t) => framed.has(t.name) && book.timelineCaches.some((cache) => cache.name === t.cache),
		),
	].map((entry) => entry.name);
}

function shape(wb: Workbook) {
	const book = wb.slicers;
	const cache = (name: string) => book?.caches.find((c) => c.name === name);
	const timelineCache = (name: string) => book?.timelineCaches.find((c) => c.name === name);
	return {
		frames: wb.sheets.map((sheet) =>
			sheet.drawings
				.filter((d) => d.kind === 'slicer' || d.kind === 'timeline')
				.map((d) => d.name)
				.sort(),
		),
		slicers: (book?.slicers ?? [])
			.map((s) => {
				const target = slicerTarget(wb, cache(s.cache)!);
				return `${s.name} -> ${target?.kind === 'table' ? `${target.sheet.name}/${target.table.name}` : (target?.kind ?? 'nothing')}`;
			})
			.sort(),
		timelines: (book?.timelines ?? [])
			.map((t) => {
				const pivots = timelineCache(t.cache)?.pivots.map((p) => {
					const sheet = wb.sheets.find((s) => s.sheetId === p.tabId);
					return `${sheet?.name}/${p.name}`;
				});
				return `${t.name} -> ${pivots?.join(',')}`;
			})
			.sort(),
		kept: framedSlicers(wb).sort(),
	};
}

async function tableWorkbook() {
	const wb = createWorkbook({ sheets: ['Data'] });
	const s = createEditSession(wb);
	s.setRangeValues(0, { row: 0, col: 0 }, [
		['Name', 'Qty'],
		['a', 1],
		['b', 2],
	]);
	s.createTable(0, R('A1:B3'), true);
	s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
	return { wb, s };
}

describe('a copied sheet gets its own slicers', () => {
	it('a table slicer is copied onto the copy table; live == reload; undo and redo', async () => {
		const { wb, s } = await tableWorkbook();
		s.duplicateSheet(0);
		const live = shape(wb);
		expect(live.slicers).toHaveLength(2);
		expect(new Set(wb.slicers!.slicers.map((x) => x.name)).size).toBe(2);
		expect(new Set(wb.slicers!.caches.map((x) => x.name)).size).toBe(2);
		expect(live.slicers.map((x) => x.split(' -> ')[1]).sort()).toEqual([
			'Data (2)/Table1_2',
			'Data/Table1',
		]);
		expect(live.frames.map((f) => f.length)).toEqual([1, 1]);
		expect(live.kept).toHaveLength(2);
		expect(shape(await reload(wb))).toEqual(live);
		s.undo();
		expect(shape(wb).slicers).toHaveLength(1);
		expect(shape(await reload(wb))).toEqual(shape(wb));
		s.redo();
		expect(shape(wb)).toEqual(live);
		expect(shape(await reload(wb))).toEqual(live);
	});

	it('the copy owns the column filter its slicer sets', async () => {
		const { wb, s } = await tableWorkbook();
		s.duplicateSheet(0);
		const copy = wb.slicers!.slicers.find((x) => x.sheet === 1)!;
		s.setSlicerSelection(wb.slicers!.caches.find((c) => c.name === copy.cache)!.name, ['2']);
		const [original, duplicate] = wb.sheets.map((sheet) => sheet.tables[0]!.columns[1]!.filter);
		expect(original).toBeUndefined();
		expect(duplicate?.values).toEqual(['2']);
		expect(shape(await reload(wb))).toEqual(shape(wb));
	});

	it('a copy of a copy, and a second copy, get names of their own', async () => {
		const { wb, s } = await tableWorkbook();
		s.duplicateSheet(0);
		s.duplicateSheet(1);
		s.duplicateSheet(0);
		const live = shape(wb);
		expect(live.slicers).toHaveLength(4);
		expect(new Set(wb.slicers!.slicers.map((x) => x.name.toLowerCase())).size).toBe(4);
		expect(shape(await reload(wb))).toEqual(live);
	});

	it('a reloaded workbook (a rebooted engine) copies the same as a resident one', async () => {
		const { wb, s } = await tableWorkbook();
		const rebooted = await reload(wb);
		s.duplicateSheet(0);
		createEditSession(rebooted).duplicateSheet(0);
		expect(shape(rebooted)).toEqual(shape(wb));
		expect(shape(await reload(rebooted))).toEqual(shape(await reload(wb)));
	});

	it('a slicer drawn on another sheet than its table keeps that cache under a new name', async () => {
		const wb = createWorkbook({ sheets: ['Data', 'Report'] });
		const s = createEditSession(wb);
		s.setRangeValues(0, { row: 0, col: 0 }, [
			['Name', 'Qty'],
			['a', 1],
			['b', 2],
		]);
		s.createTable(0, R('A1:B3'), true);
		s.insertSlicer(0, { kind: 'table', table: 'Table1', column: 'Qty' });
		wb.sheets[1]!.drawings.push(...wb.sheets[0]!.drawings.splice(0));
		s.duplicateSheet(1);
		const live = shape(wb);
		expect(wb.slicers!.caches).toHaveLength(1);
		expect(wb.slicers!.slicers).toHaveLength(2);
		expect(live.slicers.every((x) => x.endsWith('Data/Table1'))).toBe(true);
		expect(live.frames).toEqual([[], ['Qty'], ['Qty 1']]);
		expect(shape(await reload(wb))).toEqual(live);
	});

	it('Excel table slicers: copy a real file, save and reload', async () => {
		const wb = await loadXlsx(fixture('excel-slicer-table'));
		const before = wb.slicers!.slicers.length;
		const s = createEditSession(wb);
		s.duplicateSheet(0);
		expect(wb.slicers!.slicers).toHaveLength(before * 2);
		expect(shape(await reload(wb))).toEqual(shape(wb));
		const files = (await JSZip.loadAsync(await saveXlsx(wb))).files;
		const caches = Object.keys(files).filter((f) =>
			/^xl\/slicerCaches\/slicerCache\d+\.xml$/.test(f),
		);
		expect(caches).toHaveLength(before * 2);
	});

	it('a PivotTable slicer is copied onto the copy PivotTable', async () => {
		const wb = await loadXlsx(fixture('excel-slicer-pivot'));
		const before = wb.slicers!.slicers.length;
		expect(before).toBeGreaterThan(0);
		const s = createEditSession(wb);
		const at = wb.sheets.findIndex((sheet) => sheet.drawings.some((d) => d.kind === 'slicer'));
		s.duplicateSheet(at);
		const live = shape(wb);
		expect(wb.slicers!.slicers).toHaveLength(before * 2);
		expect(live.slicers.every((x) => !x.endsWith('nothing'))).toBe(true);
		expect(live.kept).toHaveLength(before * 2);
		const ids = wb.sheets.flatMap((sheet) => (sheet.pivotTables ?? []).map((p) => p.slicerCacheId));
		expect(new Set(ids).size).toBe(ids.length);
		expect(shape(await reload(wb))).toEqual(live);
	});

	it('a slicer connected to two PivotTables is copied onto both copies', async () => {
		const wb = await loadXlsx(fixture('excel-pivot-slicer-both'));
		const s = createEditSession(wb);
		const original = structuredClone(wb.slicers!.caches[0]!.source);
		s.duplicateSheet(0);
		const [first, second] = wb.slicers!.caches;
		expect(first!.source).toEqual(original);
		const copy = wb.sheets.find((sheet) => sheet !== wb.sheets[0] && sheet.pivotTables?.length)!;
		expect(second!.source).toMatchObject({
			kind: 'pivot',
			pivots: copy.pivotTables!.map((pivot) => ({ tabId: copy.sheetId, name: pivot.name })),
		});
		expect(new Set(copy.pivotTables!.map((pivot) => pivot.slicerCacheId)).size).toBe(1);
		expect(copy.pivotTables![0]!.slicerCacheId).not.toBe(
			wb.sheets[0]!.pivotTables![0]!.slicerCacheId,
		);
		const live = shape(wb);
		const reloaded = await reload(wb);
		expect(reloaded.warnings).toEqual([]);
		expect(shape(reloaded)).toEqual(live);
	});

	it('a timeline is copied onto the copy PivotTable, whatever the restart history', async () => {
		const resident = await loadXlsx(fixture('excel-slicer-timeline'));
		const at = resident.sheets.findIndex((sheet) =>
			sheet.drawings.some((d) => d.kind === 'timeline'),
		);
		createEditSession(resident).duplicateSheet(at);
		const live = shape(resident);
		expect(resident.slicers!.timelines).toHaveLength(2);
		expect(new Set(resident.slicers!.timelines.map((x) => x.name)).size).toBe(2);
		expect(live.kept).toHaveLength(2);
		const rebooted = await reload(resident);
		expect(shape(rebooted)).toEqual(live);
		// Saved, reopened (a rebooted engine), copied again: the same as copying the live one.
		const again = await loadXlsx(await saveXlsx(await loadXlsx(fixture('excel-slicer-timeline'))));
		createEditSession(again).duplicateSheet(at);
		expect(shape(again)).toEqual(live);
		const names = Object.keys((await JSZip.loadAsync(await saveXlsx(again))).files).filter((f) =>
			/^xl\/timelines\/timeline\d+\.xml$/.test(f),
		);
		expect(names).toHaveLength(2);
		for (const name of names) {
			const xml = await (await JSZip.loadAsync(await saveXlsx(again))).file(name)!.async('string');
			expect(xml.match(/<timeline\b[^>]*\sname="([^"]*)"/g)).toHaveLength(1);
		}
	});
});

describe('a copied sheet keeps its charts and gets its own code name', () => {
	it('the copy chart keeps its tick marks, axis ids, style and colour parts', async () => {
		const source = fixture('excel-features');
		const zip = await JSZip.loadAsync(source);
		const original = await zip.file('xl/charts/chart1.xml')!.async('string');
		const wb = await loadXlsx(source);
		const at = wb.sheets.findIndex((sheet) => sheet.drawings.some((d) => d.kind === 'chart'));
		createEditSession(wb).duplicateSheet(at);
		const saved = await JSZip.loadAsync(await saveXlsx(wb));
		const charts = Object.keys(saved.files).filter((f) => /^xl\/charts\/chart\d+\.xml$/.test(f));
		expect(charts).toHaveLength(2);
		const shapeOf = (xml: string) => ({
			ticks: xml.match(/<c:(major|minor)TickMark val="[a-z]+"/g) ?? [],
			axes: [...(xml.match(/<c:axId val="\d+"/g) ?? [])].sort(),
		});
		const expected = shapeOf(original);
		expect(expected.ticks.length).toBeGreaterThan(0);
		for (const part of charts) {
			const xml = await saved.file(part)!.async('string');
			expect(shapeOf(xml)).toEqual(expected);
			const rels = await saved
				.file(part.replace('charts/', 'charts/_rels/') + '.rels')!
				.async('string');
			const targets = [...rels.matchAll(/Target="([^"]+)"/g)].map((m) => m[1]!);
			expect(targets).toHaveLength(2);
			for (const target of targets) {
				expect(saved.file(`xl/charts/${target}`)).not.toBeNull();
			}
		}
		// Each chart relates to style and colour parts of its own.
		const targets = await Promise.all(
			charts.map(async (part) =>
				[
					...(
						await saved.file(part.replace('charts/', 'charts/_rels/') + '.rels')!.async('string')
					).matchAll(/Target="([^"]+)"/g),
				].map((m) => m[1]),
			),
		);
		expect(new Set(targets.flat()).size).toBe(4);
		expect(saved.file('xl/charts/style1.xml')).not.toBeNull();
		const reloaded = await loadXlsx(await saveXlsx(wb));
		expect(
			reloaded.sheets.filter((sheet) => sheet.drawings.some((d) => d.kind === 'chart')),
		).toHaveLength(2);
	});

	it('a chart edited on the copy is still written from the part it was copied from', async () => {
		const source = fixture('excel-features');
		const wb = await loadXlsx(source);
		const at = wb.sheets.findIndex((sheet) => sheet.drawings.some((d) => d.kind === 'chart'));
		const edit = createEditSession(wb);
		edit.duplicateSheet(at);
		const index = wb.sheets[at + 1]!.drawings.findIndex((d) => d.kind === 'chart');
		edit.updateChart(at + 1, index, { showLegend: false });
		const saved = await JSZip.loadAsync(await saveXlsx(wb));
		const charts = Object.keys(saved.files).filter((f) => /^xl\/charts\/chart\d+\.xml$/.test(f));
		expect(charts).toHaveLength(2);
		for (const part of charts) {
			const rels = await saved
				.file(part.replace('charts/', 'charts/_rels/') + '.rels')!
				.async('string');
			expect([...rels.matchAll(/Target="([^"]+)"/g)]).toHaveLength(2);
		}
	});

	it('the copy takes a code name no other worksheet has', async () => {
		const bytes = await miniPackage({
			sheets: [
				{
					name: 'One',
					xml: ws(
						'<row r="1"><c r="A1"><v>1</v></c></row>',
						'<sheetPr codeName="Sheet1"><tabColor rgb="FF00FF00"/></sheetPr>',
					),
				},
			],
		});
		const wb = await loadXlsx(bytes);
		createEditSession(wb).duplicateSheet(0);
		createEditSession(wb).duplicateSheet(0);
		const saved = await JSZip.loadAsync(await saveXlsx(wb));
		const codes: string[] = [];
		for (const file of Object.keys(saved.files).filter((f) =>
			/^xl\/worksheets\/sheet\d+\.xml$/.test(f),
		)) {
			const xml = await saved.file(file)!.async('string');
			codes.push(/<sheetPr[^>]*\scodeName="([^"]*)"/.exec(xml)?.[1] ?? '');
		}
		expect(codes).toHaveLength(3);
		expect(codes.every(Boolean)).toBe(true);
		expect(new Set(codes.map((c) => c.toLowerCase())).size).toBe(3);
		expect(codes).toContain('Sheet1');
		void HEAD;
	});
});
