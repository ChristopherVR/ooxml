import { describe, expect, it } from 'vitest';
import { renderChartSvg } from './chart-svg';
import { categoryLevelRuns } from './chart-svg-category-levels';
import { chartSummaryView } from './chart-view';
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

	it('keeps the joined label on horizontal bars and where the rows would crowd out the plot', () => {
		expect(texts(summary({ chartType: 'bar' })).some(({ text }) => text === 'North')).toBe(false);
		const deep = Array.from({ length: 64 }, () => ['a', 'b', 'c']);
		expect(texts(summary({ categoryLevels: deep })).some(({ text }) => text === 'a')).toBe(false);
	});
});
