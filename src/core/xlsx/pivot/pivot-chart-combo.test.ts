import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { refreshPivotPlots } from '../edit/pivot-chart-plots';
import { createEditSession } from '../edit/session';
import { loadXlsx } from '../read';
import { saveXlsx } from '../write';
import { pivotGrid } from './aggregate';
import { matchPivotSeries, pivotChartTable, pivotComboIndices } from './chart-binding';
import { pivotChartSeries } from './chart-series';
import { anchor, chartOf, combo, setup } from './chart-test-support';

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

it('resets a changed series count to the first plot, as Excel 16 does, and removes orphan axes', async () => {
	const { book, edit, name } = await combo();
	edit.setCellInput(0, 3, 1, 'Desks');
	const original = chartOf(book).chartSpace!;
	original.pivotFormatsXml =
		'<c:pivotFmts><c:pivotFmt><c:idx val="1"/><c:spPr><a:noFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/></c:spPr></c:pivotFmt></c:pivotFmts>';
	const axes = original.plotArea.groups[0]!.axisIds;
	edit.refreshPivotTable(1, name);
	expect(chartOf(book).extraGroups).toBeUndefined();
	const reopened = await loadXlsx(await saveXlsx(book));
	const chart = chartOf(reopened);
	expect(chart.chartType).toBe('column');
	expect(chart.chartSpace!.plotArea.axes.map((axis) => axis.id)).toEqual(axes);
	expect(chart.series.map((entry) => [entry.name, entry.values])).toEqual([
		['Chairs', [null, 15]],
		['Desks', [4, null]],
		['Pens', [20, null]],
	]);
	expect(chart.chartSpace!.pivotFormatsXml?.match(/<c:pivotFmt>/g)).toHaveLength(3);
	expect(chart.chartSpace!.pivotFormatsXml).toContain('<c:idx val="2"/><c:spPr><a:noFill');
	expect(edit.undo()).toBe(true);
	expect(chartOf(book).chartSpace).toEqual(original);
});

it('updates the report and every linked chart together when an item filter removes a series', async () => {
	const { book, edit, name } = await combo();
	edit.addPivotChart(0, 1, name, anchor);
	const before = structuredClone(book.sheets);
	edit.updatePivotTable(1, name, {
		itemFilters: [{ field: 'Product', hidden: ['Chairs'] }],
	});
	const reopened = await loadXlsx(await saveXlsx(book));
	for (const chart of [chartOf(reopened), reopened.sheets[0]!.drawings[0]]) {
		expect(chart).toMatchObject({
			chartType: 'column',
			series: [{ name: 'Pens', categories: ['North'], values: [20] }],
		});
		expect(chart).not.toHaveProperty('extraGroups');
	}
	edit.undo();
	expect(book.sheets).toEqual(before);
});

it('retains a renamed series on its own axis even when the new caption sorts first', async () => {
	const { book, edit, name } = await combo();
	edit.setCellInput(0, 1, 1, 'Apples');
	edit.refreshPivotTable(1, name);
	const chart = chartOf(await loadXlsx(await saveXlsx(book)));
	expect(chart.series[0]).toMatchObject({
		name: 'Apples',
		values: [20, null],
		valuesRef: "'Pivot Report'!$C$7:$C$8",
	});
	expect(chart.extraGroups?.[0]).toMatchObject({
		secondary: true,
		series: [{ name: 'Chairs', values: [4, 15] }],
	});
});

it('matches a complete replacement in global index order across plot groups', async () => {
	const { book, edit, name } = await combo();
	edit.setCellInput(0, 1, 1, 'Apples');
	for (const row of [2, 3]) edit.setCellInput(0, row, 1, 'Zebra');
	edit.refreshPivotTable(1, name);
	const chart = chartOf(await loadXlsx(await saveXlsx(book)));
	expect(chart.series[0]).toMatchObject({ name: 'Zebra', values: [4, 15] });
	expect(chart.extraGroups?.[0]?.series[0]).toMatchObject({ name: 'Apples', values: [20, null] });
});

it.each(['bar', 'pie', 'ofPie', 'doughnut', 'radar'] as const)(
	'refreshes an imported %s plot without converting its type',
	async (kind) => {
		const { book, name } = await combo();
		const group = chartOf(book).chartSpace!.plotArea.groups[1]!;
		group.kind = kind;
		group.element = kind + 'Chart';
		delete group.grouping;
		if (kind === 'bar') group.barDirection = 'bar';
		if (kind === 'pie' || kind === 'doughnut' || kind === 'ofPie') group.axisIds = [];
		if (kind === 'ofPie') group.ofPieType = 'bar';
		if (kind === 'radar') group.radarStyle = 'marker';
		const imported = await loadXlsx(await saveXlsx(book));
		expect(pivotChartTable(imported, chartOf(imported))?.canEditFields).toBe(true);
		const session = createEditSession(imported);
		session.setCellInput(0, 2, 2, '88');
		session.refreshPivotTable(1, name);
		const overlay = chartOf(await loadXlsx(await saveXlsx(imported))).chartSpace!.plotArea
			.groups[1]!;
		expect(overlay.kind).toBe(kind);
		if (kind === 'ofPie') expect(overlay.ofPieType).toBe('bar');
		expect(overlay.series[0]!.values?.cache?.points.map((point) => point.value)).toEqual([
			'4',
			'88',
		]);
	},
);

it.each(['compact', 'tabular'] as const)(
	'writes sparse inner-to-outer categories for %s row fields and refreshes them',
	async (layout) => {
		const { book, edit, name } = await combo();
		edit.setCellInput(0, 3, 3, '2026');
		edit.refreshPivotTable(1, name, { pageFilter: null, secondRowField: 'Year', layout });
		const reopened = await loadXlsx(await saveXlsx(book));
		const chart = chartOf(reopened);
		expect(pivotChartTable(reopened, chart)?.canEditFields).toBe(true);
		expect(chart.series[0]?.categories).toEqual(['North / 2025', 'North / 2026', 'South / 2026']);
		expect(chart.categoryLevels).toEqual([
			['2025', '2026', '2026'],
			['North', '', 'South'],
		]);
		for (const group of chart.chartSpace!.plotArea.groups) {
			const categories = group.series[0]!.categories!;
			expect(categories).toMatchObject({
				kind: 'multiLvlStrRef',
				levelPointCount: 3,
				levels: [
					{
						points: [
							{ index: 0, value: '2025' },
							{ index: 1, value: '2026' },
							{ index: 2, value: '2026' },
						],
					},
					{
						points: [
							{ index: 0, value: 'North' },
							{ index: 2, value: 'South' },
						],
					},
				],
			});
			expect(categories.formula).toContain(layout === 'compact' ? '$B$5:$B$' : '$B$5:$C$');
		}
		const session = createEditSession(reopened);
		session.updatePivotTable(1, name, { itemFilters: [{ field: 'Region', hidden: ['South'] }] });
		expect(chartOf(reopened).extraGroups?.[0]?.series[0]?.values).toEqual([null, 4]);
		session.deletePivotTable(1, name);
		const detached = chartOf(await loadXlsx(await saveXlsx(reopened)));
		expect(detached.extraGroups?.[0]?.series[0]?.categories).toEqual([
			'North / 2025',
			'North / 2026',
		]);
		expect(detached.categoryLevels).toBeUndefined();
		expect(detached.extraGroups?.[0]?.series[0]?.categoriesRef).toBeUndefined();
	},
);

it.each(['compact', 'tabular'] as const)(
	'keeps the plotted categories and values when copying a %s PivotChart sheet',
	async (layout) => {
		const { book, edit, name } = await combo();
		edit.setCellInput(0, 3, 3, '2026');
		edit.refreshPivotTable(1, name, { pageFilter: null, secondRowField: 'Year', layout });
		const copy = edit.duplicateSheet(2);
		const reopened = await loadXlsx(await saveXlsx(book));
		const original = chartOf(reopened);
		const drawing = reopened.sheets[copy]!.drawings[0]!;
		if (drawing.kind !== 'chart') throw new Error('Missing duplicate chart');
		expect(drawing.series[0]!.values).toEqual([20, null, null]);
		expect(drawing.series[0]!.categories).toEqual(original.series[0]!.categories);
		expect(drawing.categoryLevels).toEqual(original.categoryLevels);
		expect(drawing.extraGroups?.[0]?.series).toEqual(original.extraGroups?.[0]?.series);
	},
);

it.each(['duplicate index', 'unsupported group'] as const)(
	'leaves a combination with a %s intact',
	async (problem) => {
		const { book, edit, name } = await combo();
		edit.addPivotChart(0, 1, name, anchor);
		const chart = chartOf(book);
		const [column, overlay] = chart.chartSpace!.plotArea.groups;
		if (problem === 'duplicate index') overlay!.series[0]!.index = column!.series[0]!.index!;
		if (problem === 'unsupported group') overlay!.is3D = true;
		const before = structuredClone(book.sheets);
		expect(pivotChartTable(book, chart)?.canEditFields).toBe(false);
		expect(() => edit.refreshPivotTable(1, name)).toThrow(/cannot match/);
		expect(() => edit.updatePivotTable(1, name, { name: 'Rename' })).toThrow(/cannot match/);
		expect(pivotChartTable(book, chart)?.pivot.name).toBe(name);
		expect(book.sheets).toEqual(before);
	},
);

it('refreshes a combination whose file caches no points or captions', async () => {
	const { book, edit, name } = await combo();
	const chart = chartOf(book);
	const [column, overlay] = chart.chartSpace!.plotArea.groups;
	const [columnIndex, overlayIndex] = [column, overlay].map((group) => group!.series[0]!.index!);
	for (const group of [column!, overlay!]) {
		const [series] = group.series;
		delete series!.values!.cache;
		series!.categories = { kind: 'multiLvlStrRef' };
		delete series!.tx!.text;
		delete series!.tx!.value;
	}
	expect(pivotComboIndices(chart.chartSpace!)).toEqual(
		new Map([['', [columnIndex!, overlayIndex!].sort((a, b) => a - b)]]),
	);
	expect(pivotChartTable(book, chart)?.canEditFields).toBe(true);
	edit.refreshPivotTable(1, name);
	const groups = chartOf(book).chartSpace!.plotArea.groups;
	expect(groups.map((group) => group.series[0]!.index)).toEqual([columnIndex, overlayIndex]);
	for (const group of groups) {
		expect(group.series[0]!.tx?.text).toBeTruthy();
		expect(group.series[0]!.values?.cache?.points.length).toBeGreaterThan(0);
	}
});

it('matches series that share a caption in index order', async () => {
	const { book } = await combo();
	const space = chartOf(book).chartSpace!;
	const [column, overlay] = space.plotArea.groups;
	column!.series[0]!.tx = { value: '1' };
	overlay!.series[0]!.tx = { value: '1' };
	column!.series[0]!.index = 5;
	overlay!.series[0]!.index = 2;
	expect(pivotComboIndices(space)).toEqual(new Map([['1', [2, 5]]]));
	const entry = (value: number) => ({ name: '1', categories: ['North'], values: [value] });
	const updated = refreshPivotPlots(space, [entry(10), entry(20)]).plotArea.groups;
	expect(updated.map((group) => group.series[0]!.index)).toEqual([5, 2]);
	expect(updated.map((group) => group.series[0]!.values?.cache?.points[0]?.value)).toEqual([
		'20',
		'10',
	]);
	expect(matchPivotSeries(pivotComboIndices(space)!, ['1', 'other', '1', '1'])).toEqual([
		2,
		undefined,
		5,
		undefined,
	]);
});

it('keeps the formatting of captionless series when the number of report columns changes', async () => {
	const { book } = await combo();
	const space = chartOf(book).chartSpace!;
	const [column] = space.plotArea.groups;
	const [series] = column!.series;
	const paint = (value: string) => ({
		fill: { kind: 'solid' as const, color: { kind: 'srgb' as const, value, transforms: [] } },
	});
	space.plotArea.groups = [
		{
			...column!,
			series: [
				{ ...series!, index: 3, order: 1, tx: {}, spPr: paint('00FF00') },
				{ ...series!, index: 1, order: 0, tx: {}, spPr: paint('FF0000') },
			],
		},
	];
	const entry = (name: string) => ({ name, categories: ['North'], values: [1] });
	const [group] = refreshPivotPlots(space, ['A', 'B', 'C'].map(entry)).plotArea.groups;
	expect(group!.series.map(({ tx, spPr }) => [tx?.text, spPr])).toEqual([
		['A', paint('FF0000')],
		['B', paint('00FF00')],
		['C', undefined],
	]);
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
