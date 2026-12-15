import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read';
import { chartObjectFromSpace } from '../read/chart';
import { saveXlsx } from '../write';
import { chartSpaceFromObject } from '../write/chart-space';
import { pivotGrid } from './aggregate';
import { pivotChartTable } from './chart-binding';
import { pivotChartSeries } from './chart-series';
import { anchor, chartOf, setup } from './chart-test-support';

// Excel 16 writes the column group first even when the line is series zero.
async function combo(kind: 'line' | 'area' = 'line') {
	const { book, name } = setup();
	const chart = chartOf(book);
	const [chairs, pens] = chart.series;
	const { plotArea } = chartSpaceFromObject({
		...chart,
		series: [pens!],
		extraGroups: [
			{
				chartType: kind,
				secondary: true,
				series: [{ ...chairs!, nameRef: "'Pivot Report'!$C$5:$C$6" }],
			},
		],
	});
	const [column, overlay] = plotArea.groups;
	const bar = column!.series[0]!;
	const line = overlay!.series[0]!;
	bar.index = bar.order = 1;
	line.index = line.order = 0;
	line.values!.cache!.formatCode = '0.00';
	book.sheets[2]!.drawings[0] = chartObjectFromSpace({ ...chart.chartSpace!, plotArea }, chart);
	const loaded = await loadXlsx(await saveXlsx(book));
	return { book: loaded, edit: createEditSession(loaded), name };
}

it.each(['line', 'area'] as const)(
	'refreshes column + %s series by name across sheets and a report move',
	async (kind) => {
		const { book, edit, name } = await combo(kind);
		const original = chartOf(book).chartSpace!;
		expect(pivotChartTable(book, chartOf(book))?.canEditFields).toBe(true);
		edit.setCellInput(0, 1, 2, '100');
		edit.setCellInput(0, 2, 2, '50');
		edit.refreshPivotTable(1, name);
		expect(chartOf(book).series[0]).toMatchObject({ name: 'Pens', values: [100, null] });
		expect(chartOf(book).extraGroups?.[0]).toMatchObject({
			chartType: kind,
			secondary: true,
			series: [{ name: 'Chairs', values: [4, 50] }],
		});
		edit.undo();
		expect(chartOf(book).series[0]?.values).toEqual([20, null]);
		expect(chartOf(book).extraGroups?.[0]?.series[0]?.values).toEqual([4, 15]);
		edit.redo();
		edit.updatePivotTable(1, name, {
			name: 'Moved',
			destination: { row: 5, col: 3 },
			itemFilters: [{ field: 'Region', hidden: ['South'] }],
		});
		const bytes = await saveXlsx(book);
		const table = await (
			await JSZip.loadAsync(bytes)
		)
			.file('xl/pivotTables/pivotTable1.xml')!
			.async('string');
		expect(table).toContain('<chartFormat chart="0" format="0" series="1">');
		expect(table).toContain('<chartFormat chart="0" format="1" series="1">');
		const reopened = await loadXlsx(bytes);
		const chart = chartOf(reopened);
		expect(pivotChartTable(reopened, chart)?.pivot.name).toBe('Moved');
		expect(chart.series[0]).toMatchObject({ name: 'Pens', categories: ['North'], values: [100] });
		expect(chart.extraGroups?.[0]?.series[0]).toMatchObject({
			name: 'Chairs',
			categories: ['North'],
			values: [4],
			numberFormat: '0.00',
			nameRef: "'Pivot Report'!$E$8:$E$9",
			valuesRef: "'Pivot Report'!$E$10:$E$10",
		});
		const updated = chart.chartSpace!;
		expect(updated.pivotFormatsXml).toBe(original.pivotFormatsXml);
		expect(updated.plotArea.axes).toEqual(original.plotArea.axes);
		for (const [i, group] of updated.plotArea.groups.entries()) {
			const before = original.plotArea.groups[i]!.series[0]!;
			expect(group.series[0]?.index).toBe(before.index);
			expect(group.series[0]?.order).toBe(before.order);
			expect(group.series[0]?.spPr).toEqual(before.spPr);
		}
	},
);

it('keeps global format indices independent of the report column order', async () => {
	const { book, edit, name } = await combo();
	const [column, overlay] = chartOf(book).chartSpace!.plotArea.groups;
	column!.series[0]!.index = 0;
	overlay!.series[0]!.index = 1;
	edit.refreshPivotTable(1, name);
	const bytes = await saveXlsx(book);
	const table = await (
		await JSZip.loadAsync(bytes)
	)
		.file('xl/pivotTables/pivotTable1.xml')!
		.async('string');
	expect([...table.matchAll(/<chartFormat chart="0" format="(\d+)"/g)].map((m) => m[1])).toEqual([
		'1',
		'0',
	]);
});

it('does not produce a partial series match at the series or point limit', () => {
	const { book } = setup();
	const { pivot } = pivotChartTable(book, chartOf(book))!;
	const grid = pivotGrid(pivot);
	const leaf = grid.columnEntries!.find((entry) => entry.kind === 'leaf')!;
	const columns = Array.from({ length: 129 }, (_, i) => ({ ...leaf, values: [String(i)] }));
	expect(
		pivotChartSeries(pivot, { ...grid, columnEntries: columns }, 'Pivot Report', true),
	).toEqual([]);
	const rows = Array.from({ length: 25_001 }, () => ({ indices: [0] }));
	expect(pivotChartSeries(pivot, { ...grid, rowEntries: rows }, 'Pivot Report', true)).toEqual([]);
});

it('refuses a new series instead of assigning it to the first plot', async () => {
	const { book, edit, name } = await combo();
	edit.setCellInput(0, 3, 1, 'Desks');
	const before = structuredClone(book.sheets);
	expect(() => edit.refreshPivotTable(1, name)).toThrow(/cannot match/);
	expect(book.sheets).toEqual(before);
});

it('refuses a membership change before touching either the table or any linked chart', async () => {
	const { book, edit, name } = await combo();
	edit.addPivotChart(0, 1, name, anchor);
	const before = structuredClone(book.sheets);
	expect(() =>
		edit.updatePivotTable(1, name, {
			itemFilters: [{ field: 'Product', hidden: ['Chairs'] }],
		}),
	).toThrow(/cannot match/);
	expect(book.sheets).toEqual(before);
	edit.undo();
	expect(book.sheets[0]!.drawings).toHaveLength(0);
});

it.each([
	'duplicate caption',
	'duplicate index',
	'multilevel category',
	'unsupported group',
] as const)('leaves a combination with a %s intact', async (problem) => {
	const { book, edit, name } = await combo();
	const chart = chartOf(book);
	const [column, overlay] = chart.chartSpace!.plotArea.groups;
	if (problem === 'duplicate caption') overlay!.series[0]!.tx = { value: 'Pens' };
	if (problem === 'duplicate index') overlay!.series[0]!.index = column!.series[0]!.index!;
	if (problem === 'multilevel category')
		overlay!.series[0]!.categories = { kind: 'multiLvlStrRef' };
	if (problem === 'unsupported group') overlay!.is3D = true;
	expect(pivotChartTable(book, chart)?.canEditFields).toBe(false);
	expect(() => edit.refreshPivotTable(1, name)).toThrow(/cannot match/);
	expect(() => edit.updatePivotTable(1, name, { name: 'Rename' })).toThrow(/cannot match/);
	expect(pivotChartTable(book, chart)?.pivot.name).toBe(name);
});

it('detaches the cached data in every plot when deleting the PivotTable', async () => {
	const { book, edit, name } = await combo();
	edit.deletePivotTable(1, name);
	const chart = chartOf(await loadXlsx(await saveXlsx(book)));
	expect(chart.chartSpace?.pivotSource).toBeUndefined();
	const groups = chart.chartSpace!.plotArea.groups;
	for (const group of groups) {
		expect(group.series[0]?.tx?.reference).toBeUndefined();
		expect(group.series[0]?.categories?.formula).toBeUndefined();
		expect(group.series[0]?.values?.formula).toBeUndefined();
	}
	expect(chart.series[0]?.values).toEqual([20, null]);
	expect(chart.extraGroups?.[0]?.series[0]).toMatchObject({ name: 'Chairs', values: [4, 15] });
});
