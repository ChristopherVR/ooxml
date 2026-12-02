import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { PptxHandler } from '../index';
import type { PptxChartData } from '../core/types';
import { exportPptxPdf } from './index';

async function chartFixture(name: string, edit?: (chart: PptxChartData) => void) {
	const source = await readFile(
		new URL(`./__fixtures__/issues-659-665/${name}.pptx`, import.meta.url),
	);
	const handler = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(source).buffer);
		const chart = data.slides[0]?.elements.find((element) => element.type === 'chart')?.chartData;
		if (!chart) throw new Error('Expected the fixture chart');
		edit?.(chart);
		const { bytes, report } = await exportPptxPdf(data);
		expect(report.omitted).toEqual([]);
		const pdf = await openPdf(bytes);
		expect(pdf.pageCount).toBe(1);
		const page = await pdf.page(0, { images: true });
		return { ...page, paths: page.paths ?? [] };
	} finally {
		handler.dispose();
	}
}

it.each(['chart-area-no-sppr', 'chart-area-no-sppr-control'])(
	'shows the yellow slide through %s (#659)',
	async (name) => {
		const page = await chartFixture(name);
		const largeFills = page.rules.filter(
			({ filled, x0, y0, x1, y1 }) => filled && x1 - x0 > 300 && y1 - y0 > 200,
		);
		expect(largeFills.map(({ color }) => color)).toEqual(['#ffe699']);
		expect(page.spans.map(({ text }) => text)).toEqual(expect.arrayContaining(['Q1', 'Q4']));
	},
);

const percentTicks = Array.from({ length: 10 }, (_, index) => `${5 * index}%`);

it('prints the authored value-axis format on all ticks (#660)', async () => {
	const page = await chartFixture('axis-number-format');
	expect(page.spans.map(({ text }) => text).filter((text) => text.endsWith('%'))).toEqual(
		percentTicks,
	);
});

it('uses the cached source format on a source-linked value axis (#660)', async () => {
	const page = await chartFixture('axis-number-format', (chart) => {
		const axis = chart.axes?.find(({ axisType }) => axisType === 'valAx');
		if (!axis || !chart.series[0]) throw new Error('Expected the fixture value axis and series');
		axis.numFmt = { formatCode: '0.00', sourceLinked: true };
		chart.series[0].numberFormat = '0"%"';
	});
	expect(page.spans.map(({ text }) => text).filter((text) => text.endsWith('%'))).toEqual(
		percentTicks,
	);
});

it.each([
	['combo-primary-axes', false, [133.27, 165.28]],
	['combo-secondary-axis', true, [127.03, 207.06]],
] as const)(
	'draws the separate bar and line series in %s (#661)',
	async (name, secondary, bounds) => {
		const page = await chartFixture(name);
		const line = page.paths.find(
			({ stroke, segments }) =>
				stroke === '#c00000' && segments.filter(({ op }) => op === 'L').length === 3,
		);
		expect(line).toBeDefined();
		expect(line?.lineWidth).toBeCloseTo(2.25);
		expect(Math.abs((line?.y0 ?? 0) - bounds[0])).toBeLessThan(2);
		expect(Math.abs((line?.y1 ?? 0) - bounds[1])).toBeLessThan(2);
		expect(page.rules.some(({ filled, color }) => filled && color === '#a5a5a5')).toBe(true);
		expect(page.rules.some(({ filled, color }) => filled && color === '#c00000')).toBe(false);
		expect(
			page.spans.filter(({ x, text }) => x < 60 && /^\d+$/u.test(text)).map(({ text }) => text),
		).toEqual(Array.from({ length: 11 }, (_, i) => String(i * 50)));
		expect(
			page.spans.filter(({ x, text }) => x > 650 && /^\d+$/u.test(text)).map(({ text }) => text),
		).toEqual(secondary ? Array.from({ length: 11 }, (_, i) => String(20 + i * 2)) : []);
		expect(page.spans.map(({ text }) => text)).toEqual(
			expect.arrayContaining(['Q1', 'Q2', 'Q3', 'Q4']),
		);
	},
);

it('centres white 14 pt bold percentage labels inside the columns (#662)', async () => {
	const page = await chartFixture('data-label-format');
	const labels = page.spans.filter(({ text }) => /^\d+%$/u.test(text));
	expect(labels.map(({ text }) => text)).toEqual(['10%', '20%', '30%', '40%']);
	const bars = page.rules.filter(({ filled, color }) => filled && color === '#4472c4');
	expect(bars).toHaveLength(labels.length);
	for (const [index, label] of labels.entries()) {
		const bar = bars[index];
		if (!bar) throw new Error('Expected the bar for this label');
		expect(label).toMatchObject({ color: '#ffffff', font: { bold: true } });
		expect(label.fontSize).toBeCloseTo(14);
		expect(label.x + label.width / 2 - (bar.x0 + bar.x1) / 2).toBeCloseTo(0, 1);
		expect(Math.abs(label.y - (bar.y0 + bar.y1) / 2)).toBeLessThan(6);
	}
	expect(Math.abs((labels.at(-1)?.y ?? 0) - 202.8)).toBeLessThan(2);
});

it.each([
	['doughnut-hole-25', 0.25],
	['doughnut-hole-66', 0.66],
] as const)('retains the authored hole ratio in %s (#663)', async (name, ratio) => {
	const page = await chartFixture(name);
	const slices = page.paths.filter(
		({ fill, segments }) => fill && segments.some(({ op }) => op === 'C'),
	);
	expect(slices).toHaveLength(4);
	const top = slices.find(({ x0, y0 }) => Math.abs(x0 - 360) < 0.01 && y0 < 50);
	const start = top?.segments[0];
	const inner = top?.segments.filter(({ op }) => op === 'C').at(-1);
	if (start?.op !== 'M' || inner?.op !== 'C')
		throw new Error('Expected both arcs of the first slice');
	expect(inner.x).toBeCloseTo(start.x);
	// The centre is the centre of the fixture graphic frame.
	expect((189 - inner.y) / (189 - start.y)).toBeCloseTo(ratio);
});

it('retains both authored line widths in the PDF path strokes (#664)', async () => {
	const page = await chartFixture('line-width');
	expect(
		page.paths
			.filter(({ stroke }) => stroke === '#1f4e79' || stroke === '#c00000')
			.map(({ stroke, lineWidth }) => [stroke, lineWidth]),
	).toEqual([
		['#1f4e79', 0.75],
		['#c00000', 4.5],
	]);
});

it('plots the eight scatter X values at their numeric spacing without a red line (#665)', async () => {
	const page = await chartFixture('scatter-markers-only');
	const xTicks = page.spans.filter(({ text, y }) => y > 328 && y < 338 && /^\d+$/u.test(text));
	expect(xTicks.map(({ text }) => text)).toEqual(['0', '2', '4', '6', '8', '10', '12', '14']);
	const marks = page.paths.filter(({ fill }) => fill === '#c00000');
	expect(marks).toHaveLength(8);
	expect(page.paths.some(({ stroke }) => stroke === '#c00000')).toBe(false);
	for (const [index, expectedX] of [
		148.62, 191.82, 235.14, 278.34, 321.54, 408.06, 494.46, 580.98,
	].entries()) {
		const mark = marks[index];
		if (!mark) throw new Error('Expected a marker for each source X value');
		expect(mark.segments.filter(({ op }) => op === 'C')).toHaveLength(4);
		expect(Math.abs((mark.x0 + mark.x1) / 2 - expectedX)).toBeLessThan(1);
	}
});
