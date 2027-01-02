import { describe, expect, it } from 'vitest';
import { renderChartSvg } from './chart-svg';
import {
	categoryLevelRow,
	categoryLevelRuns,
	categoryParentRoom,
	categoryParentRuns,
	fitCategoryLevels,
	MAX_DRAWN_PARENTS,
} from './chart-svg-category-levels';
import { cartesianAxes } from './chart-svg-cartesian';
import { chartSummaryView } from './chart-view';
import type { ChartAxis } from '../model';
import type { ChartSvgOptions } from './chart-svg-text-metrics';
import type { ChartSummary, ChartThemePalette } from './summary';

const theme: ChartThemePalette = {
	colors: Array<string>(12).fill('4472C4'),
	majorFont: 'Calibri',
	minorFont: 'Calibri',
};

const summary = (more: Partial<ChartSummary> = {}): ChartSummary => ({
	chartType: 'column',
	showLegend: false,
	series: [
		{
			name: 'Pens',
			categories: ['North / 2025', 'North / 2026', 'South / 2026'],
			values: [1, 2, 3],
		},
	],
	categoryLevels: [
		['2025', '2026', '2026'],
		['North', '', 'South'],
	],
	...more,
});

const texts = (
	chart: ChartSummary,
	height = 300,
	options: ChartSvgOptions = {},
): { x: number; y: number; text: string }[] => {
	const svg = renderChartSvg(chartSummaryView(chart, theme), 480, height, options);
	return [...svg.matchAll(/<text x="([^"]+)" y="([^"]+)"[^>]*>([^<]*)</g)].map((m) => ({
		x: Number(m[1]),
		y: Number(m[2]),
		text: m[3]!,
	}));
};

describe('multi-level category axis', () => {
	it('starts a run at each cached parent and extends it over the empty points', () => {
		expect(categoryLevelRuns(['North', '', 'South', '', ''], 5)).toEqual([
			{ label: 'North', start: 0, end: 1 },
			{ label: 'South', start: 2, end: 4 },
		]);
		// A repeated parent under another ancestor is a run of its own.
		expect(categoryLevelRuns(['A', 'A'], 2)).toHaveLength(2);
	});

	it('draws the leaves in one row and each parent centred over its run below', () => {
		const labels = texts(summary());
		const leaves = labels.filter(({ text }) => /^202[56]$/.test(text));
		const north = labels.find(({ text }) => text === 'North')!;
		expect(leaves.map(({ text }) => text)).toEqual(['2025', '2026', '2026']);
		expect(north.x).toBeCloseTo((leaves[0]!.x + leaves[1]!.x) / 2, 1);
		expect(north.y).toBeGreaterThan(leaves[0]!.y);
		expect(labels.find(({ text }) => text === 'South')!.x).toBeCloseTo(leaves[2]!.x, 1);
		expect(labels.some(({ text }) => text.includes(' / '))).toBe(false);
	});

	it('draws the parents of horizontal bars in a column left of the leaves, over their runs', () => {
		const labels = texts(summary({ chartType: 'bar' }));
		const leaves = labels.filter(({ text }) => /^202[56]$/.test(text));
		const north = labels.find(({ text }) => text === 'North')!;
		const south = labels.find(({ text }) => text === 'South')!;
		expect(leaves).toHaveLength(3);
		expect(north.y).toBeCloseTo((leaves[0]!.y + leaves[1]!.y) / 2, 1);
		expect(south.y).toBeCloseTo(leaves[2]!.y, 1);
		expect(north.x).toBe(south.x);
		// The leaves end at `x`, so all of their text is right of the column.
		expect(leaves[0]!.x - north.x).toBeGreaterThan(30);
		expect(north.x).toBeGreaterThan(0);
		// The first category is at the bottom unless the axis is reversed.
		expect(north.y).toBeGreaterThan(south.y);
		const axis: ChartAxis = {
			...{ kind: 'cat', id: 1, scaling: { orientation: 'maxMin' } },
			...{ majorGridlines: false, minorGridlines: false },
		};
		const reversed = texts(summary({ chartType: 'bar', axes: [axis] }));
		const y = (name: string) => reversed.find(({ text }) => text === name)!.y;
		expect(y('North')).toBeLessThan(y('South'));
	});

	it('shortens a long parent and leaves it out where the plot area leaves no room', () => {
		const long = 'An unusually long name of a sales region that no column can hold';
		const levels = [
			['2025', '2026', '2026'],
			[long, '', 'South'],
		];
		const labels = texts(summary({ chartType: 'bar', categoryLevels: levels }));
		expect(labels.some(({ text }) => text === long)).toBe(false);
		expect(labels.some(({ text }) => text.startsWith('An unusually'))).toBe(true);
		const plotLayout = { layoutTarget: 'inner', xMode: 'edge', yMode: 'edge' } as const;
		const placed = texts(
			summary({
				chartType: 'bar',
				plotLayout: { ...plotLayout, x: 0.05, y: 0.1, width: 0.9, height: 0.8 },
			}),
		);
		expect(placed.some(({ text }) => text === 'South')).toBe(false);
		// The leaves are shortened to the 20 px left of the bars.
		expect(placed.filter(({ text }) => text === '2…')).toHaveLength(3);
		expect(placed.some(({ text }) => text.includes(' / '))).toBe(false);
		// Nor do the rows of columns leave the chart under a plot placed close to its bottom.
		const low = summary({
			plotLayout: { ...plotLayout, x: 0.1, y: 0.1, width: 0.8, height: 0.8 },
		});
		expect(texts(low).some(({ text }) => text === 'South')).toBe(false);
		const high = summary({
			plotLayout: { ...plotLayout, x: 0.1, y: 0.1, width: 0.8, height: 0.7 },
		});
		expect(texts(high).some(({ text }) => text === 'South')).toBe(true);
	});

	it('drops the outermost levels first and never the plot where the chart is small', () => {
		const levels = [['leaf'], ['near'], ['far']];
		expect(fitCategoryLevels(levels, 40, 20)).toEqual(levels);
		expect(fitCategoryLevels(levels, 39.9, 20)).toEqual([['leaf'], ['near']]);
		expect(fitCategoryLevels(levels, 19.9, 20)).toEqual([['leaf']]);
		expect(fitCategoryLevels(levels, -5, 20)).toEqual([['leaf']]);
		expect(categoryParentRoom(240, 220)).toBe(80);
		expect(categoryParentRoom(240, 100)).toBe(40);
		// The labels are 13.33 px high, so a parent row is 20 px: a third of 60 px.
		const names = (height: number) =>
			texts(summary(), height).flatMap(({ text }) => (/[a-z]/i.test(text) ? [text] : []));
		expect(names(70)).toEqual([]);
		expect(names(80)).toEqual(['North', 'South']);
	});

	it('bounds the parents whatever the size of the text and the chart', () => {
		const level = Array.from({ length: 5000 }, () => 'a');
		const levels = Array.from({ length: 64 }, () => level);
		expect(categoryLevelRow(0)).toBe(6);
		expect(categoryParentRuns(levels, 5000, 3.9, 0.01)).toEqual([]);
		const runs = categoryParentRuns(levels, 5000, 4, 0.01);
		expect(runs).toHaveLength(MAX_DRAWN_PARENTS);
		expect(runs.every(({ row }) => row === 0)).toBe(true);
	});

	it('spreads printed leaves over the blank ones beside them, as for one level', () => {
		const long = 'A long name of a month that one band cannot hold';
		const levels = [
			[long, '', ''],
			['North', '', 'South'],
		];
		const shown = (chart: ChartSummary) =>
			texts(chart, 300, { powerpointPrint: {} }).find(({ text }) => text.startsWith('A long'))!
				.text;
		const flat = summary({
			series: [{ name: 'Pens', categories: levels[0]!, values: [1, 2, 3] }],
			categoryLevels: [],
		});
		expect(shown(summary({ categoryLevels: levels }))).toBe(shown(flat));
	});

	it('keeps a quarter of the chart area for the plot, however many levels there are', () => {
		const deep = Array.from({ length: 64 }, (_, i) => (i ? [`p${i}`, '', 'z'] : ['a', 'b', 'c']));
		for (const chartType of ['column', 'bar'] as const)
			for (const options of [
				{},
				{ calcPrint: true },
				{ powerpointPrint: {} },
				{ wordAxisTitleLayout: true },
			] as const)
				for (const height of [60, 120, 300, 900]) {
					const area = { x: 8, y: 8, w: height, h: height };
					const size = { width: height + 16, height: height + 16 };
					const model = chartSummaryView(summary({ chartType, categoryLevels: deep }), theme);
					const { plot } = cartesianAxes(model, area, [], size, options)!;
					expect(Math.min(plot.w, plot.h)).toBeGreaterThan(height / 4 - 0.01);
				}
		const labels = texts(summary({ categoryLevels: deep }));
		expect(labels.some(({ text }) => text === 'p1')).toBe(true);
		expect(labels.some(({ text }) => text === 'p63')).toBe(false);
		expect(labels.some(({ text }) => text.includes(' / '))).toBe(false);
	});

	it.each([
		['calc print', { calcPrint: true }],
		['PowerPoint print', { powerpointPrint: {} }],
		['Word', { wordAxisTitleLayout: true }],
	] as const)('reserves the parent rows and columns in the %s layout', (_, options) => {
		for (const chartType of ['column', 'bar'] as const) {
			const labels = texts(summary({ chartType }), 300, options);
			const leaves = labels.filter(({ text }) => /^202[56]$/.test(text));
			const north = labels.find(({ text }) => text === 'North')!;
			expect(leaves.map(({ text }) => text)).toEqual(['2025', '2026', '2026']);
			const along = chartType === 'bar' ? 'y' : 'x';
			expect(north[along]).toBeCloseTo((leaves[0]![along] + leaves[1]![along]) / 2, 0);
			if (chartType === 'bar') expect(north.x).toBeLessThan(leaves[0]!.x);
			else {
				expect(north.y).toBeCloseTo(leaves[0]!.y + 20, 1);
				expect(north.y).toBeLessThan(300 - 4);
			}
		}
	});

	it('escapes the labels of every level', () => {
		const levels = [
			['<a>', 'b', 'c'],
			['<b>&', '', '"'],
		];
		for (const more of [{}, { dataTable: {} }]) {
			const chart = summary({ categoryLevels: levels, ...more });
			const svg = renderChartSvg(chartSummaryView(chart, theme), 480, 300);
			expect(svg).toContain('>&lt;a&gt;<');
			expect(svg).toContain('>&lt;b&gt;&amp;<');
			expect(svg).not.toContain('<b>');
		}
	});
});

describe('multi-level category header of a data table', () => {
	const table = (more: Partial<ChartSummary> = {}) => summary({ dataTable: {}, ...more });

	it('puts the parents in spanning cells between the leaves and the series', () => {
		const labels = texts(table());
		const find = (name: string) => labels.find(({ text }) => text === name)!;
		const leaves = labels.filter(({ text }) => /^202[56]$/.test(text));
		expect(leaves).toHaveLength(3);
		const row = find('North').y - leaves[0]!.y;
		expect(row).toBe(19);
		expect(find('Pens').y - find('North').y).toBeCloseTo(row, 1);
		expect(find('North').x).toBeCloseTo((leaves[0]!.x + leaves[1]!.x) / 2, 1);
		expect(find('South').x).toBeCloseTo(leaves[2]!.x, 1);
	});

	it('reserves the header rows and draws no border inside a spanning cell', () => {
		const lines = (chart: ChartSummary) => {
			const svg = renderChartSvg(chartSummaryView(chart, theme), 480, 300);
			const group = /<g data-chart-part="dataTable">(.*?)<\/g>/su.exec(svg)![1]!;
			return [...group.matchAll(/<line x1="([^"]+)" y1="([^"]+)" x2="([^"]+)" y2="([^"]+)"/g)].map(
				(m) => m.slice(1).map(Number) as [number, number, number, number],
			);
		};
		const single = lines(summary({ dataTable: {}, categoryLevels: [] }));
		const double = lines(table());
		const extent = (all: [number, number, number, number][]) => ({
			top: Math.min(...all.map(([, y]) => y)),
			bottom: Math.max(...all.map(([, , , y]) => y)),
		});
		expect(extent(double).bottom).toBeCloseTo(extent(single).bottom, 1);
		expect(extent(double).top).toBeCloseTo(extent(single).top - 19, 1);
		const { top } = extent(double);
		const middle = top + 19 * 1.5;
		const crossing = double.filter(([x1, y1, x2, y2]) => x1 === x2 && y1 < middle && y2 > middle);
		// The two ends of the header and the boundary of South, but not the one inside North.
		expect(new Set(crossing.map(([x]) => x)).size).toBe(3);
	});

	it('drops parents a small table has no room for and keeps the joined label when switched off', () => {
		const small = texts(table(), 110);
		expect(small.some(({ text }) => text === 'North')).toBe(false);
		expect(small.filter(({ text }) => /^202[56]$/.test(text))).toHaveLength(3);
		const axis: ChartAxis = {
			...{ kind: 'cat', id: 1, scaling: {}, noMultiLevelLabels: true },
			...{ majorGridlines: false, minorGridlines: false },
		};
		const joined = texts(table({ axes: [axis] }));
		expect(joined.some(({ text }) => text === 'North / 2025')).toBe(true);
		expect(joined.some(({ text }) => text === 'North')).toBe(false);
	});
});
