import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { parseChartSpace } from '../../../chart/index';
import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { ChartPptxElement, PptxSlide } from '../../core/types';

const chartOf = (slides: PptxSlide[]) =>
	slides
		.flatMap((slide) => slide.elements)
		.find((item): item is ChartPptxElement => item.type === 'chart')!.chartData!;

/** The values of each series of the saved part by `c:idx`. */
async function valuesByIndex(handler: PptxHandler, slides: PptxSlide[]) {
	const zip = await JSZip.loadAsync(await handler.save(slides));
	const { chartSpace } = parseChartSpace(await zip.file('ppt/charts/chart1.xml')!.async('string'));
	return Object.fromEntries(
		chartSpace.plotArea.groups
			.flatMap(({ series }) => series)
			.map(({ index, values }) => [
				index,
				values?.cache?.points.map((point) => Number(point.value)),
			]),
	);
}

/** A stacked column chart with three series, loaded from a file with its workbook. */
async function loadedChart() {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank')
		.addChart(
			'bar',
			{
				categories: ['North', 'South'],
				series: [
					{ name: 'A', values: [1, 2] },
					{ name: 'B', values: [3, 4] },
					{ name: 'C', values: [5, 6] },
				],
				grouping: 'stacked',
				embedWorkbook: true,
			},
			{ x: 50, y: 50, width: 500, height: 300 },
		)
		.build();
	data.slides.push(slide);
	const loader = new PptxHandler();
	const bytes = await handler.save(data.slides);
	const { slides } = await loader.load(bytes.slice().buffer as ArrayBuffer);
	return { handler: loader, slides, chart: chartOf(slides) };
}

/** The same chart with a workbook its write-back cannot land in. */
async function chartWithPendingWorkbook() {
	const loaded = await loadedChart();
	const { chart } = loaded;
	chart.externalData = { ...chart.externalData!, targetPath: '../embeddings/Missing.xlsx' };
	return loaded;
}

describe('joined chart groups while a workbook write is pending', () => {
	it('keeps later edits on the series they were made on', async () => {
		const { handler, slides, chart } = await chartWithPendingWorkbook();
		chart.series[0]!.values = [10, 20];
		await handler.save(slides);

		chart.series.find(({ name }) => name === 'B')!.seriesChartType = 'line';
		await handler.save(slides);
		// The part lists the column series together, and the data follows it.
		expect(chart.series.map(({ name }) => name)).toEqual(['A', 'C', 'B']);

		chart.series.find(({ name }) => name === 'B')!.values = [30, 40];
		expect(await valuesByIndex(handler, slides)).toEqual({ 0: [10, 20], 1: [30, 40], 2: [5, 6] });
	});

	it('gives each series its own index when the joining save also moves the data to new ranges', async () => {
		const { handler, slides, chart } = await loadedChart();
		chart.series.find(({ name }) => name === 'B')!.seriesChartType = 'line';
		// More categories than the bounded ranges hold: the save writes the data to a new sheet.
		chart.categories = [...chart.categories, 'East'];
		for (const [at, series] of chart.series.entries()) series.values = [...series.values, 7 + at];
		await handler.save(slides);
		expect(chart.series.map(({ name, idx }) => [name, idx])).toEqual([
			['A', 0],
			['C', 2],
			['B', 1],
		]);
		expect(await valuesByIndex(handler, slides)).toEqual({
			0: [1, 2, 7],
			1: [3, 4, 8],
			2: [5, 6, 9],
		});
	});
});

describe('chart data published after a save joined groups', () => {
	it('keeps every series its own values over a file with the groups apart', async () => {
		const { handler, slides, chart } = await loadedChart();
		chart.series.find(({ name }) => name === 'B')!.seriesChartType = 'line';
		const bytes = await handler.save(slides);
		const open = async () => {
			const loader = new PptxHandler();
			const loaded = await loader.load(bytes.slice().buffer as ArrayBuffer);
			return { loader, slides: loaded.slides, chart: chartOf(loaded.slides) };
		};
		const owner = await open();
		const peer = await open();
		expect(peer.chart.series.map(({ name }) => name)).toEqual(['A', 'C', 'B']);

		delete owner.chart.series.find(({ name }) => name === 'B')!.seriesChartType;
		await owner.loader.save(owner.slides);
		owner.chart.series.find(({ name }) => name === 'C')!.values = [50, 60];

		// What a shared room hands the peer: the owner's whole chart, as JSON.
		const published = JSON.parse(JSON.stringify(owner.chart)) as typeof owner.chart;
		const element = peer.slides
			.flatMap((slide) => slide.elements)
			.find((item): item is ChartPptxElement => item.type === 'chart')!;
		element.chartData = published;
		expect(await valuesByIndex(peer.loader, peer.slides)).toEqual({
			0: [1, 2],
			1: [3, 4],
			2: [50, 60],
		});
	});
});
