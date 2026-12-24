import { describe, expect, it } from 'vitest';
import { renderChartSvg } from './chart-svg';
import { categoryLevelRuns } from './chart-svg-category-levels';
import { chartSummaryView } from './chart-view';
import type { ChartAxis } from '../model';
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

const texts = (chart: ChartSummary, height = 300): { x: number; y: number; text: string }[] => {
	const svg = renderChartSvg(chartSummaryView(chart, theme), 480, height);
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

	it('shortens a long parent and joins the levels where the plot area leaves no room', () => {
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
	});

	it('keeps the joined label where the rows or columns would crowd out the plot', () => {
		const deep = Array.from({ length: 64 }, () => ['a', 'b', 'c']);
		expect(texts(summary({ categoryLevels: deep })).some(({ text }) => text === 'a')).toBe(false);
		const bars = summary({ chartType: 'bar', categoryLevels: deep });
		expect(texts(bars).some(({ text }) => text === 'a')).toBe(false);
	});
});
