import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { PptxHandler } from '../index';
import { exportPptxPdf } from './index';

async function chartGallery() {
	const bytes = await readFile(
		new URL('../__tests__/fixtures/e2e/chart-gallery.pptx', import.meta.url),
	);
	return new PptxHandler().load(new Uint8Array(bytes).buffer);
}

it('reserves the native print bands around automatic column and line charts', async () => {
	const data = await chartGallery();
	const { bytes } = await exportPptxPdf(data, { slides: [0, 1, 8, 9] });
	const pdf = await openPdf(bytes);

	// These plot edges were measured in PowerPoint 16's PDF of the chart gallery.
	// Left bands vary with tick labels, so the width checks allow standard-font substitution.
	for (const [index, left] of [70.92, 70.92, 75.99, 83.14].entries()) {
		const { rules } = await pdf.page(index);
		const bottom = rules.find((rule) => rule.kind === 'line' && rule.y0 === rule.y1);
		expect(bottom).toBeDefined();
		expect(Math.abs((bottom?.x0 ?? 0) - left)).toBeLessThan(4);
		expect(Math.abs((bottom?.x1 ?? 0) - 664)).toBeLessThan(0.2);
		expect(Math.abs((bottom?.y0 ?? 0) - 310.87)).toBeLessThan(0.2);
	}
	const line = await pdf.page(1);
	expect(line.spans.map(({ text }) => text)).toEqual(
		expect.arrayContaining(['Revenue', 'Cost', 'Q1', 'Q2', 'Q3', 'Q4']),
	);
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
