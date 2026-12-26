// Acceptance workbooks with slicers and timelines our writer authored: made in an edit session,
// received from a co-author, over several PivotTables, and beside other filters of the report.
// Used by `xlsx-acceptance-build.ts`.
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { peer, sync } from '../xlsx/collab/test-support/peers';
import { createEditSession } from '../xlsx/edit/index';
import type { Workbook } from '../xlsx/model';
import { loadXlsx } from '../xlsx/read/index';
import { slicerItems } from '../xlsx/slicer/items';
import { createWorkbook } from '../xlsx/workbook';
import { saveXlsx } from '../xlsx/write/index';

type Build = [string, () => Promise<Workbook> | Workbook];

const ROWS = [
	['Category', 'Amount', 'Day', 'Paid'],
	['Fruit', '10', '2025-01-15', '2025-02-01'],
	['Veg', '5', '2025-02-10', '2025-03-01'],
	['Fruit', '7', '2025-03-20', '2025-03-25'],
	['Nuts', '3', '2025-04-02', '2025-04-09'],
];
const february = { start: '2025-02-01T00:00:00', end: '2025-02-28T00:00:00' };
const march = { start: '2025-03-01T00:00:00', end: '2025-03-31T00:00:00' };

/** A table on Data and `reports` PivotTables over its cells on Summary. */
function base(reports = 1) {
	const wb = createWorkbook({ sheets: ['Data', 'Summary'] });
	const s = createEditSession(wb, { autoRowHeight: false });
	ROWS.forEach((row, r) => row.forEach((value, c) => s.setCellInput(0, r, c, value)));
	const pivots = Array.from({ length: reports }, (_, i) =>
		s.createPivotTable(
			1,
			{ row: i * 20, col: 0 },
			{ source: 'Data!A1:D5', rowField: 'Category', valueField: 'Amount' },
		),
	);
	const table = s.createTable(0, { start: { row: 0, col: 0 }, end: { row: 4, col: 3 } }, true);
	return { wb, s, pivots, table: table.name };
}

function onTable(): Workbook {
	const { wb, s, table } = base();
	const name = s.insertSlicer(0, { kind: 'table', table, column: 'Category' });
	s.updateSlicer(name, { caption: 'Kind', columnCount: 2, style: 'SlicerStyleDark2' });
	const cache = wb.slicers!.caches[0]!;
	s.setSlicerSelection(cache.name, [
		slicerItems(wb, cache).find((item) => item.label === 'Fruit')!.key,
	]);
	return wb;
}

/** What `b` saves after `a` inserted a slicer on the table, one on the report and a timeline. */
async function fromCoAuthor(): Promise<Workbook> {
	const { wb, pivots, table } = base();
	const bytes = await saveXlsx(wb);
	const a = peer(await loadXlsx(bytes), undefined, 1);
	const b = peer(await loadXlsx(bytes), a, 2);
	a.edit.insertSlicer(0, { kind: 'table', table, column: 'Category' });
	a.edit.insertSlicer(1, { kind: 'pivot', pivot: pivots[0]!, field: 'Category' });
	a.edit.insertTimeline(1, { pivot: pivots[0]!, field: 'Day' });
	sync(a, b);
	return b.edit.workbook;
}

const fixture = (fixtures: string, name: string) =>
	loadXlsx(readFileSync(join(fixtures, `excel-pivot-${name}.xlsx`)));

/** Excel's slicer over two reports: connected by us, filtered, and its sheet copied. */
async function severalReports(fixtures: string, copy: boolean): Promise<Workbook> {
	const wb = await fixture(fixtures, copy ? 'slicer-both' : 'slicer-one');
	const s = createEditSession(wb);
	const cache = wb.slicers!.caches[0]!;
	if (copy) s.duplicateSheet(0);
	else
		s.setSlicerConnections(cache.name, [
			{ sheet: 0, name: 'CatPivot' },
			{ sheet: 0, name: 'RegionPivot' },
		]);
	return wb;
}

/** Two reports over one cache, as Refresh All leaves them, with one slicer and one timeline. */
function ownReports(what: 'slicer' | 'timeline'): Workbook {
	const { wb, s, pivots } = base(2);
	for (const pivot of wb.sheets[1]!.pivotTables!) pivot.cacheId = 1;
	const refs = pivots.map((name) => ({ sheet: 1, name }));
	if (what === 'timeline') {
		const cache = `NativeTimeline_${s.insertTimeline(1, { pivot: pivots[0]!, field: 'Paid' })}`;
		s.setTimelineSelection(cache, march);
		s.setSlicerConnections(cache, refs);
	} else {
		s.insertSlicer(1, { kind: 'pivot', pivot: pivots[0]!, field: 'Category' });
		const cache = wb.slicers!.caches[0]!;
		s.setSlicerConnections(cache.name, refs);
		s.setSlicerSelection(cache.name, [slicerItems(wb, cache)[0]!.key]);
	}
	return wb;
}

/** A co-author's refresh has reached one of two reports: they are saved as two caches. */
async function halfRefreshed(fixtures: string): Promise<Workbook> {
	const wb = await severalReports(fixtures, false);
	const reports = wb.sheets[0]!.pivotTables!;
	const late = reports.findIndex((pivot) => pivot.name === 'RegionPivot');
	const before = structuredClone(reports[late]!);
	const s = createEditSession(wb);
	const data = wb.sheets.findIndex((sheet) => sheet.name === 'Data');
	s.setCellInput(data, 1, 2, '500');
	s.refreshPivotTable(0, 'CatPivot');
	wb.sheets[0]!.pivotTables![late] = before;
	return wb;
}

function timeline(filtered: boolean): Workbook {
	const { wb, s, pivots } = base();
	const name = s.insertTimeline(1, { pivot: pivots[0]!, field: 'Paid' });
	s.updateTimeline(name, { level: 1, caption: 'Paid on' });
	s.setTimelineSelection(`NativeTimeline_${name}`, filtered ? march : february);
	return wb;
}

/** A timeline on Paid beside a Date Filter on Day, which is on the rows. */
function timelineBesideDateFilter(): Workbook {
	const { wb, s, pivots } = base();
	const [name] = pivots;
	s.updatePivotTable(1, name!, { rowField: 'Day' });
	const day = wb.sheets[0]!.rows.get(3)!.get(2)!.value as number;
	s.updatePivotTable(1, name!, { condition: { kind: 'dateOlderThan', value: day + 1 } });
	const added = s.insertTimeline(1, { pivot: name!, field: 'Paid' });
	s.setTimelineSelection(`NativeTimeline_${added}`, march);
	return wb;
}

export const slicerBuilds = (fixtures: string): Build[] => [
	['slicer-table.xlsx', onTable],
	['slicer-co-author.xlsx', fromCoAuthor],
	['slicer-connected.xlsx', () => severalReports(fixtures, false)],
	['slicer-copied-sheet.xlsx', () => severalReports(fixtures, true)],
	['slicer-own-reports.xlsx', () => ownReports('slicer')],
	['slicer-half-refreshed.xlsx', () => halfRefreshed(fixtures)],
	['timeline-own-reports.xlsx', () => ownReports('timeline')],
	['timeline-one.xlsx', () => timeline(false)],
	['timeline-beside-date-filter.xlsx', timelineBesideDateFilter],
];
