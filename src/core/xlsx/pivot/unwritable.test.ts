import { describe, expect, it } from 'vitest';
import { loadXlsxChartEngine } from '../chart-engine';
import { getCell } from '../cells';
import { createEditSession } from '../edit/session';
import type { PivotTable, Workbook } from '../model';
import { loadXlsx } from '../read/index';
import { markShared } from '../shared-view';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';

/** Two reports on one sheet, each with a slicer of its own. */
function book(): { workbook: Workbook; bad: PivotTable; good: PivotTable } {
	const workbook = createWorkbook({ sheets: ['Data', 'Summary'] });
	const edit = createEditSession(workbook);
	['Kind', 'Sum', 'Fruit', '3', 'Veg', '4'].forEach((text, n) =>
		edit.setCellInput(0, Math.floor(n / 2), n % 2, text),
	);
	const names = [0, 6].map((col) => {
		const name = edit.createPivotTable(
			1,
			{ row: 0, col },
			{ source: 'Data!A1:B3', rowField: 'Kind', valueField: 'Sum' },
		);
		edit.insertSlicer(1, { kind: 'pivot', pivot: name, field: 'Kind' });
		return name;
	});
	const [bad, good] = names.map((name) =>
		workbook.sheets[1]!.pivotTables!.find((pivot) => pivot.name === name)!,
	);
	return { workbook, bad: bad!, good: good! };
}

describe('saving a report whose definition cannot be laid out', () => {
	it.each<[string, Partial<PivotTable>]>([
		['a row field that is not among its fields', { rowField: 'Nowhere' }],
		['a second row field that is not', { secondRowField: 'Nowhere' }],
		['a value field that is not', { valueField: 'Nowhere' }],
	])('leaves out one with %s, and says so', async (_name, change) => {
		const { workbook, bad, good } = book();
		Object.assign(bad, change);
		markShared(workbook);
		const told: (readonly string[])[] = [];
		const options = { onPivotsLeftOut: (names: readonly string[]) => void told.push(names) };
		const saved = await loadXlsx(await saveXlsx(workbook, options));
		const sheet = saved.sheets[1]!;
		expect(sheet.pivotTables!.map(({ name }) => name)).toEqual([good.name]);
		expect(getCell(sheet, 1, 0)?.value).toBe('Fruit');
		const { slicers, caches } = saved.slicers!;
		expect(slicers).toHaveLength(1);
		expect(caches[0]!.source).toMatchObject({ pivots: [{ name: good.name }] });
		expect(sheet.drawings.filter(({ kind }) => kind === 'slicer')).toHaveLength(1);
		// The workbook on the screen keeps both, and each save says what is not in its file.
		expect(workbook.sheets[1]!.pivotTables).toHaveLength(2);
		expect(workbook.slicers!.slicers).toHaveLength(2);
		await saveXlsx(workbook, options);
		expect(told).toEqual([[bad.name], [bad.name]]);
		expect(workbook.warnings).toEqual([]);
	});

	it('does not hide an error of this program in a workbook nobody shared', async () => {
		const { workbook, bad } = book();
		bad.rowField = 'Nowhere';
		await expect(saveXlsx(workbook)).rejects.toThrow(/^(?!A PivotTable cannot be laid out)./);
	});

	it('leaves its chart with the data it shows', async () => {
		await loadXlsxChartEngine();
		const { workbook, bad, good } = book();
		const edit = createEditSession(workbook);
		const from = { row: 20, col: 0, rowOffset: 0, colOffset: 0 };
		const anchor = { from, ext: { cx: 3_000_000, cy: 2_000_000 } };
		for (const { name } of [bad, good]) edit.addPivotChart(1, 1, name, anchor);
		bad.rowField = 'Nowhere';
		markShared(workbook);
		const saved = await loadXlsx(await saveXlsx(workbook));
		const charts = saved.sheets[1]!.drawings.filter((drawing) => drawing.kind === 'chart');
		expect(charts.map(({ chartSpace }) => chartSpace?.pivotSource?.name)).toEqual([
			undefined,
			expect.stringContaining(good.name),
		]);
		expect(charts[0]!.series[0]!.values).toEqual(charts[1]!.series[0]!.values);
		// The one on the screen still shows the report.
		const shown = workbook.sheets[1]!.drawings.filter((drawing) => drawing.kind === 'chart');
		expect(shown.every(({ chartSpace }) => chartSpace?.pivotSource)).toBe(true);
	});

	it.each(['Data!A1:B3', "'It''s gone'!$A$1:$B$3", 'NoTable'])(
		'saves one whose source %j is gone',
		async (source) => {
			const { workbook, bad } = book();
			bad.source = source;
			if (source.startsWith('Data')) workbook.sheets[0]!.name = 'Renamed';
			await expect(saveXlsx(workbook)).resolves.toBeInstanceOf(Uint8Array);
		},
	);

	it('still fails for anything else that cannot be saved', async () => {
		const { workbook } = book();
		workbook.sheets.length = 0;
		await expect(saveXlsx(workbook)).rejects.toThrow('at least one sheet');
	});
});
