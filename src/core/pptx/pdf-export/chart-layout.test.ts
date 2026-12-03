import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { PptxHandler } from '../index';
import type { PptxData } from '../core/types';
import { exportPptxPdf } from './index';

async function chartGallery() {
	const bytes = await readFile(
		new URL('../__tests__/fixtures/e2e/chart-gallery.pptx', import.meta.url),
	);
	return new PptxHandler().load(new Uint8Array(bytes).buffer);
}

it('reserves the native print bands around automatic column and line charts', async () => {
	const data = await chartGallery();
	const trend = data.slides[1]?.elements.find((element) => element.type === 'chart')?.chartData
		?.series[0]?.trendlines?.[0];
	if (!trend) throw new Error('Expected the gallery line trendline');
	trend.displayEq = true;
	trend.displayRSq = true;
	const { bytes } = await exportPptxPdf(data, { slides: [0, 1, 8, 9] });
	const pdf = await openPdf(bytes);

	// These plot edges were measured in PowerPoint 16's PDF of the chart gallery.
	// Left bands vary with tick labels, so the width checks allow standard-font substitution.
	for (const [index, left] of [70.92, 70.92, 75.99, 83.14].entries()) {
		const { rules } = await pdf.page(index);
		const bottom = rules.find(
			(rule) => rule.kind === 'line' && rule.y0 === rule.y1 && rule.x1 - rule.x0 > 100,
		);
		expect(bottom).toBeDefined();
		expect(Math.abs((bottom?.x0 ?? 0) - left)).toBeLessThan(4);
		expect(Math.abs((bottom?.x1 ?? 0) - 664)).toBeLessThan(0.2);
		expect(Math.abs((bottom?.y0 ?? 0) - 310.87)).toBeLessThan(0.2);
	}
	const line = await pdf.page(1);
	expect(line.spans.map(({ text }) => text)).toEqual(
		expect.arrayContaining([
			'Revenue',
			'Cost',
			'Q1',
			'Q2',
			'Q3',
			'Q4',
			'Linear (Revenue)',
			'y = 7.4x + 40.5',
			'R² = 0.7823',
		]),
	);
});

it('prints a scatter chart on numeric axes using the native print plot bands', async () => {
	const { bytes } = await exportPptxPdf(await chartGallery(), { slides: [6] });
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map(({ text }) => text)).toEqual(
		expect.arrayContaining(['0.5', '4.5', 'Revenue', 'Cost']),
	);
	const bottom = page.rules.find(
		({ kind, x0, x1, y0, y1 }) => kind === 'line' && y0 === y1 && x1 - x0 > 100,
	);
	expect(Math.abs((bottom?.x0 ?? 0) - 70.92)).toBeLessThan(2);
	expect(Math.abs((bottom?.x1 ?? 0) - 657.67)).toBeLessThan(2);
	expect(Math.abs((bottom?.y0 ?? 0) - 310.87)).toBeLessThan(0.2);
});

it.each([
	['t', 70.92, 664, 334.95],
	['l', 129.28, 664, 334.95],
	['r', 70.92, 605.64, 334.95],
	['tr', 70.92, 605.64, 328.95],
] as const)('reserves the native plot space for a %s legend', async (position, left, right, y) => {
	const data = await chartGallery();
	const chart = data.slides[0]?.elements.find((element) => element.type === 'chart')?.chartData;
	if (!chart?.style) throw new Error('Expected the gallery column chart');
	chart.style.legendPosition = position;
	const { bytes } = await exportPptxPdf(data, { slides: [0] });
	const page = await (await openPdf(bytes)).page(0);
	const axis = page.rules.find(
		({ kind, x0, x1, y0, y1 }) => kind === 'line' && y0 === y1 && x1 - x0 > 100,
	);
	expect(Math.abs((axis?.x0 ?? 0) - left)).toBeLessThan(2);
	expect(Math.abs((axis?.x1 ?? 0) - right)).toBeLessThan(2);
	expect(Math.abs((axis?.y0 ?? 0) - y)).toBeLessThan(0.2);
});

it('keeps the doughnut legend selectable and draws the slices as vector paths', async () => {
	const { bytes } = await exportPptxPdf(await chartGallery(), { slides: [4] });
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map(({ text }) => text)).toEqual(
		expect.arrayContaining(['Doughnut', 'Q1', 'Q2', 'Q3', 'Q4']),
	);
	const slices = page.paths?.filter(
		({ fill, segments }) => fill && segments.some(({ op }) => op === 'C'),
	);
	expect(slices).toHaveLength(4);
});

it('keeps series slice spacing when projecting a doughnut into PDF', async () => {
	const data = await chartGallery();
	const chart = data.slides[4]?.elements.find((element) => element.type === 'chart')?.chartData;
	const series = chart?.series[0];
	if (!chart || !series) throw new Error('Expected the gallery doughnut chart');
	chart.firstSliceAngle = 0;
	series.values = [1, 1, 1, 1];

	const firstSliceStartX = async () => {
		const { bytes } = await exportPptxPdf(data, { slides: [4] });
		const page = await (await openPdf(bytes)).page(0);
		const start = page.paths?.find(
			({ fill, segments }) => fill && segments.some(({ op }) => op === 'C'),
		)?.segments[0];
		if (start?.op !== 'M') throw new Error('Expected the first doughnut slice');
		return start.x;
	};

	series.explosion = 0;
	const originalX = await firstSliceStartX();
	series.explosion = 30;
	expect(await firstSliceStartX()).toBeGreaterThan(originalX + 10);
});

it('prints solid area series from the first category to the last, with selectable labels', async () => {
	const { bytes, report } = await exportPptxPdf(await chartGallery(), { slides: [2] });
	expect(report.omitted).toEqual([]);
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map(({ text }) => text)).toEqual(
		expect.arrayContaining(['Revenue', 'Cost', 'Q1', 'Q2', 'Q3', 'Q4']),
	);
	const areas = page.paths?.filter(({ fill }) => fill === '#4472c4' || fill === '#ed7d31');
	expect(areas?.map(({ fill }) => fill)).toEqual(['#4472c4', '#ed7d31']);
	for (const [index, top] of [111.12, 164.57].entries()) {
		const area = areas?.[index];
		expect(area?.segments.at(-1)?.op).toBe('Z');
		// PowerPoint 16 PDF coordinates. Standard-font substitution affects the side bands.
		expect(Math.abs((area?.x0 ?? 0) - 70.92)).toBeLessThan(2);
		expect(Math.abs((area?.x1 ?? 0) - 658.1)).toBeLessThan(2);
		expect(Math.abs((area?.y0 ?? 0) - top)).toBeLessThan(0.2);
		expect(Math.abs((area?.y1 ?? 0) - 310.87)).toBeLessThan(0.2);
	}
});

it('retains an authored inner plot box in printed column charts', async () => {
	const data = await chartGallery();
	const chart = data.slides[0]?.elements.find((element) => element.type === 'chart')?.chartData;
	if (!chart) throw new Error('Expected a column chart on the gallery’s first slide');
	chart.layouts = {
		plotArea: {
			layoutTarget: 'inner',
			xMode: 'edge',
			yMode: 'edge',
			widthMode: 'factor',
			heightMode: 'factor',
			x: 0.2,
			y: 0.25,
			width: 0.5,
			height: 0.4,
		},
	};
	const { bytes } = await exportPptxPdf(data, { slides: [0] });
	const page = await (await openPdf(bytes)).page(0);
	const bottom = page.rules.find((rule) => rule.kind === 'line' && rule.y0 === rule.y1);
	expect(bottom?.x0).toBeCloseTo(171);
	expect(bottom?.x1).toBeCloseTo(486);
	expect(bottom?.y0).toBeCloseTo(249.75);
});

it('renders stock and 3D bar charts through the shared vector chart painter with selectable labels', async () => {
	const data: PptxData = {
		width: 960,
		height: 540,
		slides: [
			{
				id: '1',
				rId: 'rId1',
				slideNumber: 1,
				elements: [
					{
						type: 'chart',
						id: 'c1',
						x: 40,
						y: 40,
						width: 400,
						height: 300,
						chartData: {
							chartType: 'bar3D',
							title: '3D Sales',
							categories: ['Q1', 'Q2'],
							series: [{ name: 'North', values: [10, 25] }],
						},
					},
					{
						type: 'chart',
						id: 'c2',
						x: 480,
						y: 40,
						width: 400,
						height: 300,
						chartData: {
							chartType: 'stock',
							title: 'Ticker',
							categories: ['Mon', 'Tue'],
							series: [
								{ name: 'High', values: [120, 130] },
								{ name: 'Low', values: [100, 110] },
								{ name: 'Close', values: [115, 125] },
							],
						},
					},
				],
			},
		],
	};
	const { bytes, report } = await exportPptxPdf(data);
	expect(report.omitted).toEqual([]);
	const page = await (await openPdf(bytes)).page(0);
	const text = page.spans.map((span) => span.text).join(' ');
	expect(text).toContain('3D Sales');
	expect(text).toContain('Ticker');
	expect(text).toContain('Q1');
	expect(text).toContain('Mon');
});
