import { expect, it } from 'vitest';
import { newChartSpace } from '../edit/new-chart';
import { setChartCategoryLevels } from '../edit/series-vectors';
import { parseChartSpace } from '../parse-space';
import { rebaseChartData } from '../workbook/rebase-data';
import { writeChartSpace } from '../write-space';
import { chartSummaryFromSpace } from './summary-from-space';
import { chartSummaryView } from './chart-view';
import { renderChartSvg } from './chart-svg';
import { docxChartPaint } from '../../docx/chart-paint';
import { chartObjectFromSpace } from '../../xlsx/read/chart';
import { chartView } from '../../xlsx/layout/chart-view';
import { createWorkbook } from '../../xlsx/workbook';
import { createEditSession } from '../../xlsx/edit/session';
import { createRefEvaluator } from '../../xlsx/layout/ref-evaluator';
import { loadXlsx } from '../../xlsx/read/index';
import { saveXlsx } from '../../xlsx/write/index';

const anchor = { from: { row: 0, col: 1, rowOffset: 0, colOffset: 0 } };
const levels = [
	['2025', '2026', '2026'],
	['North', '', 'South'],
];
const labels = ['North / 2025', 'North / 2026', 'South / 2026'];
const theme = createWorkbook().theme;

function space(rows = levels) {
	const data = {
		categories: rows[0]!,
		series: [{ name: 'Sales', values: rows[0]!.map((_, i) => i + 1) }],
	};
	const chart = setChartCategoryLevels(newChartSpace(data, { kind: 'bar' }), rows);
	return parseChartSpace(writeChartSpace(rebaseChartData(chart, 'Data').chartSpace)).chartSpace;
}

const text = (svg: string) => [...svg.matchAll(/<text[^>]*>([^<]*)</g)].map((m) => m[1]);

it('retains the sparse worksheet cache while charts show each parent on screen, in Word and in print', () => {
	const chart = space();
	const before = writeChartSpace(chart);
	const summary = chartSummaryFromSpace(chart);
	const word = docxChartPaint(
		{ chartSpace: chart, placement: 'inline', notice: '', issues: [] },
		550,
		350,
	);
	const excel = chartObjectFromSpace(chart, { anchor });
	const pivot = chartObjectFromSpace(
		{ ...chart, pivotSource: { name: 'Preview', formatId: 0 } },
		{ anchor },
	);
	const shown = ['North', 'South', '2025', '2026'];
	expect(text(word.svg!)).toEqual(expect.arrayContaining(shown));
	expect(text(word.svg!)).not.toContain(labels[0]);
	for (const obj of [summary, excel, pivot]) {
		expect(obj.series[0]!.categories).toEqual(labels);
		expect(obj.series[0]!.categoriesRef).toContain('$A$2:$B$4');
		expect(obj.categoryLevels).toEqual(levels);
		const model = chartSummaryView(obj, theme);
		for (const options of [
			{},
			{ calcPrint: true },
			{ powerpointPrint: {} },
			{ wordAxisTitleLayout: true },
		] as const) {
			const drawn = text(renderChartSvg(model, 550, 350, options));
			expect(drawn).toEqual(expect.arrayContaining(shown));
			expect(drawn).not.toContain(labels[0]);
		}
	}
	expect(
		chart.plotArea.groups[0]!.series[0]!.categories!.levels![1]!.points.map((p) => p.index),
	).toEqual([0, 2]);
	expect(writeChartSpace(chart)).toEqual(before);
});

it.each([false, true])(
	'reads the live rectangular range once per series (transposed %s)',
	(transposed) => {
		const chart = space();
		const cat = chart.plotArea.groups[0]!.series[0]!.categories!;
		if (transposed) cat.formula = 'Data!$A$2:$C$3';
		const obj = chartObjectFromSpace(chart, { anchor });
		let reads = 0;
		const model = chartView(createWorkbook(), 0, obj, (ref) => {
			if (ref !== cat.formula) return [];
			reads++;
			return transposed
				? ['East', null, 'West', 2025, 2026, 2026]
				: ['East', 2025, null, 2026, 'West', 2026];
		});
		expect(reads).toBe(1);
		expect(model.categories).toEqual(['East / 2025', 'East / 2026', 'West / 2026']);
		expect(model.categoryLevels).toEqual([levels[0], ['East', '', 'West']]);
		expect(obj.series[0]!.categories).toEqual(labels);
		expect(
			chartView(createWorkbook(), 0, obj, (ref) => (ref === cat.formula ? ['short'] : []))
				.categories,
		).toEqual(labels);
	},
);

it.each([false, true])(
	'uses the values direction for a square live range (by row %s)',
	async (byRow) => {
		const book = createWorkbook({ sheets: ['Data'] });
		const edit = createEditSession(book);
		const rows = byRow
			? [
					['East', 'West'],
					['Jan', 'Feb'],
					[1, 2],
				]
			: [
					['East', 'Jan', 1],
					['West', 'Feb', 2],
				];
		edit.setRangeValues(0, { row: 1, col: 0 }, rows);
		const chart = space([
			['Jan', 'Feb'],
			['North', 'South'],
		]);
		if (byRow) chart.plotArea.groups[0]!.series[0]!.values!.formula = 'Data!$A$4:$B$4';
		const obj = chartObjectFromSpace(chart, {
			anchor: { ...anchor, ext: { cx: 4500000, cy: 3000000 } },
		});
		book.sheets[0]!.drawings.push(obj);
		const expected = ['East / Jan', 'West / Feb'];
		expect(chartView(book, 0, obj, createRefEvaluator(book)).categories).toEqual(expected);
		const reopened = await loadXlsx(await saveXlsx(book));
		const saved = reopened.sheets[0]!.drawings[0]!;
		expect(saved.kind === 'chart' && saved.series[0]!.categories).toEqual(expected);
	},
);

it('keeps two category columns and sparse parent positions when a new chart is saved', async () => {
	const book = createWorkbook({ sheets: ['Data'] });
	const edit = createEditSession(book);
	edit.setRangeValues(0, { row: 0, col: 0 }, [
		['Region', 'Year', 'Sales'],
		['East', '2025', 1],
		[null, '2026', 2],
		['West', '2026', 3],
	]);
	const original = chartObjectFromSpace(space(), {
		anchor: { ...anchor, ext: { cx: 4_500_000, cy: 3_000_000 } },
	});
	book.sheets[0]!.drawings.push(original);
	const opened = await loadXlsx(await saveXlsx(book));
	const chart = opened.sheets[0]!.drawings[0]!;
	if (chart.kind !== 'chart') throw new Error('Missing chart');
	const source = chart.chartSpace!.plotArea.groups[0]!.series[0]!.categories!;
	expect(source).toMatchObject({
		kind: 'multiLvlStrRef',
		formula: 'Data!$A$2:$B$4',
		levelPointCount: 3,
	});
	expect(source.levels![1]!.points).toEqual([
		{ index: 0, value: 'East' },
		{ index: 2, value: 'West' },
	]);
	expect(chart.series[0]!.categories).toEqual(['East / 2025', 'East / 2026', 'West / 2026']);
	createEditSession(opened).setCellInput(0, 1, 0, 'Northeast');
	const live = chartView(opened, 0, chart, createRefEvaluator(opened));
	expect(live.categories).toEqual(['Northeast / 2025', 'Northeast / 2026', 'West / 2026']);
	expect(original.series[0]!.categories).toEqual(labels);
});

it.each(['categories', 'values'] as const)(
	'reads a live label range when the %s cache is missing or empty',
	(which) => {
		const chart = space();
		const series = chart.plotArea.groups[0]!.series[0]!;
		if (which === 'categories') {
			delete series.categories!.levels;
			delete series.categories!.levelPointCount;
		} else {
			series.values!.cache = { type: 'number', pointCount: 0, points: [] };
		}
		const obj = chartObjectFromSpace(chart, { anchor });
		const model = chartView(createWorkbook(), 0, obj, (ref) =>
			ref === series.categories!.formula
				? ['East', 2025, null, 2026, 'West', 2026]
				: ref === series.values!.formula
					? [1, 2, 3]
					: [],
		);
		expect(model.categories).toEqual(['East / 2025', 'East / 2026', 'West / 2026']);
		expect(model.categoryLevels).toEqual([levels[0], ['East', '', 'West']]);
	},
);

it('uses the shortened category range when a worksheet row is deleted before saving', async () => {
	const book = createWorkbook({ sheets: ['Data'] });
	const edit = createEditSession(book);
	edit.setRangeValues(0, { row: 1, col: 0 }, [
		['East', 'Jan', 1],
		[null, 'Feb', 2],
		['West', 'Mar', 3],
	]);
	const object = chartObjectFromSpace(
		space([
			['Jan', 'Feb', 'Mar'],
			['East', '', 'West'],
		]),
		{ anchor: { ...anchor, ext: { cx: 4500000, cy: 3000000 } } },
	);
	book.sheets[0]!.drawings.push(object);
	edit.deleteRows(0, 2, 1);
	const live = book.sheets[0]!.drawings[0]!;
	if (live.kind !== 'chart') throw new Error('Missing chart');
	const remaining = ['East / Jan', 'West / Mar'];
	expect(chartView(book, 0, live, createRefEvaluator(book)).categories).toEqual(remaining);
	const opened = await loadXlsx(await saveXlsx(book));
	const saved = opened.sheets[0]!.drawings[0]!;
	if (saved.kind !== 'chart') throw new Error('Missing chart');
	expect(saved.series[0]!.categories).toEqual(remaining);
	expect(saved.series[0]!.values).toEqual([1, 3]);
	expect(saved.series[0]!.categoriesRef).toContain('$A$2:$B$3');
});

it('reads the axis from the first series that actually supplies categories', () => {
	const chart = space();
	const group = chart.plotArea.groups[0]!;
	const first = group.series[0]!;
	group.series.push({ ...structuredClone(first), index: 1, order: 1 });
	delete first.categories;
	const summary = chartSummaryFromSpace(chart);
	expect(chartSummaryView(summary, theme).categoryLevels).toEqual(levels);
	const model = chartSummaryView(summary, theme, {
		evaluateRef: (ref) =>
			ref === summary.series[1]!.categoriesRef ? ['East', 2025, null, 2026, 'West', 2026] : [],
	});
	expect(model.categoryLevels).toEqual([levels[0], ['East', '', 'West']]);
	expect(model.categories).toEqual(['East / 2025', 'East / 2026', 'West / 2026']);
});

it('keeps the last category when the first plotted series is shorter than the shared axis', () => {
	const chart = space();
	const group = chart.plotArea.groups[0]!;
	const first = group.series[0]!;
	group.series.push({ ...structuredClone(first), index: 1, order: 1 });
	first.values!.cache!.points.pop();
	first.values!.cache!.pointCount = 2;
	const model = chartSummaryView(chartSummaryFromSpace(chart), theme);
	expect(model.series[0]!.values).toHaveLength(2);
	expect(model.categories).toEqual(labels);
	expect(model.categoryLevels).toEqual(levels);
});

it('clears an explicit blank parent in a pivot path while sparse parent positions carry forward', () => {
	const chart = space();
	chart.pivotSource = { name: 'Preview', formatId: 0 };
	const parent = chart.plotArea.groups[0]!.series[0]!.categories!.levels![1]!;
	expect(chartSummaryFromSpace(chart).series[0]!.categories).toEqual(labels);
	parent.points.splice(1, 0, { index: 1, value: '' });
	expect(chartSummaryFromSpace(chart).series[0]!.categories).toEqual([
		'North / 2025',
		'2026',
		'South / 2026',
	]);
});

it('joins sparse parent runs without filling missing leaves or folding repeated names', () => {
	const obj = chartSummaryFromSpace(
		space([
			['One', '', 'Three'],
			['A', '', 'A'],
			['North', '', 'South'],
		]),
	);
	expect(obj.series[0]!.categories).toEqual(['North / A / One', 'North / A', 'South / A / Three']);
	expect(obj.categoryLevels?.[1]).toEqual(['A', '', 'A']);
});

it('draws the levels on a date axis as text and joins them where the axis switches them off', () => {
	for (const mode of ['date', 'hidden'] as const) {
		const chart = space();
		const axis = chart.plotArea.axes.find((a) => a.kind === 'cat')!;
		if (mode === 'date') axis.kind = 'date';
		if (mode === 'hidden') axis.noMultiLevelLabels = true;
		const model = chartSummaryView(chartSummaryFromSpace(chart), theme);
		expect(model.categories).toEqual(labels);
		expect(model.dateCategories).toBeUndefined();
		for (const options of [{}, { wordAxisTitleLayout: true }, { powerpointPrint: {} }] as const) {
			const drawn = text(renderChartSvg(model, 550, 350, options));
			expect(drawn.includes('North')).toBe(mode === 'date');
			expect(drawn.includes(labels[0])).toBe(mode === 'hidden');
		}
	}
});

it('does not put a date leaf on a calendar scale when its first categories have no parent', () => {
	const chart = space([
		['45000', '45031', '45062'],
		['', '', 'South'],
	]);
	chart.plotArea.axes.find((a) => a.kind === 'cat')!.kind = 'date';
	const model = chartSummaryView(chartSummaryFromSpace(chart), theme);
	expect(text(renderChartSvg(model, 550, 350))).toEqual(
		expect.arrayContaining(['45000', '45031', '45062', 'South']),
	);
});

it('limits expansion to the chart view and keeps over-budget caches sparse', () => {
	const chart = space();
	const source = chart.plotArea.groups[0]!.series[0]!.categories!;
	source.levelPointCount = 2 ** 30;
	const parent = source.levels![1]!;
	parent.points.push({ index: 2 ** 29, value: 'Far away' });
	parent.viewLength = 2;
	expect(chartSummaryFromSpace(chart).categoryLevels).toEqual([levels[0], ['North', '']]);
	source.levels = Array.from({ length: 65 }, () => parent);
	expect(chartSummaryFromSpace(chart).categoryLevels).toBeUndefined();
});
