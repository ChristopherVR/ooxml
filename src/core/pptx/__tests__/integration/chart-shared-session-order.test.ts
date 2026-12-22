import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { getCell } from '../../../xlsx/cells';
import { loadXlsx } from '../../../xlsx/read/index';
import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { cloneSlide } from '../../core/utils/clone-utils';
import { chartDataAddSeries, chartDataRemoveSeries } from '../../core/utils/chart-data-utils';
import { PptxHandler } from '../../core/PptxHandler';
import type { ChartPptxElement, PptxChartData, PptxSlide } from '../../core/types';

// A save that joins chart groups lists the series in the file group by group. In a shared session
// the data keeps its order, so every later save pairs the two by `c:idx`.
const SHARED = { sharedSession: true };

const elementOf = (slides: PptxSlide[]) =>
	slides
		.flatMap((slide) => slide.elements)
		.find((item): item is ChartPptxElement => item.type === 'chart')!;
const chartOf = (slides: PptxSlide[]): PptxChartData => elementOf(slides).chartData!;
const byName = (chart: PptxChartData, name: string) =>
	chart.series.find((series) => series.name === name)!;
const names = (chart: PptxChartData) => chart.series.map(({ name }) => name);

async function reopen(bytes: Uint8Array) {
	const handler = new PptxHandler();
	const { slides } = await handler.load(bytes.slice().buffer as ArrayBuffer);
	return { handler, slides, chart: chartOf(slides) };
}

/** Three stacked column series with a hidden legend entry and labels on B, loaded from a file. */
async function openChart() {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	data.slides.push(
		createSlide('Blank')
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
			.build(),
	);
	const opened = await reopen(await handler.save(data.slides));
	const { chart } = opened;
	chart.style = { ...chart.style, hasLegend: true, legendEntries: [{ index: 1, deleted: true }] };
	byName(chart, 'B').dataLabelOptions = {
		showVal: true,
		dataLabelsRange: { formula: 'Sheet1!$F$2:$F$3', cache: ['x', 'y'] },
	};
	return reopen(await opened.handler.save(opened.slides));
}

/** What a chart says about each series, by its index. */
function described(chart: PptxChartData) {
	const hidden = new Set(
		chart.style?.legendEntries?.flatMap((entry) => (entry.deleted ? [entry.index] : [])),
	);
	return Object.fromEntries(
		chart.series.map((series, at) => [
			series.idx,
			{
				name: series.name,
				values: series.values,
				color: series.color,
				type: series.seriesChartType ?? chart.chartType,
				labels: series.dataLabelOptions?.showVal ?? false,
				range: series.dataLabelOptions?.dataLabelsRange,
				hidden: hidden.has(at),
			},
		]),
	);
}

/** The name and values each series of the saved part reads from the embedded workbook, by index. */
async function workbookColumns(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file('ppt/charts/chart1.xml')!.async('string');
	const embedded = Object.keys(zip.files).filter((path) =>
		/^ppt\/embeddings\/.+\.xlsx$/u.test(path),
	);
	expect(embedded).toHaveLength(1);
	const book = await loadXlsx(await zip.file(embedded[0]!)!.async('uint8array'));
	const read = (part: string) => {
		const [, sheet, column, first, last = first] =
			/<c:f>'?([^!<']+)'?!\$([A-Z])\$(\d+)(?::\$[A-Z]\$(\d+))?<\/c:f>/u.exec(part)!;
		const worksheet = book.sheets.find((entry) => entry.name === sheet)!;
		const rows = Array.from({ length: Number(last) - Number(first) + 1 }, (_, at) => at);
		return rows.map(
			(row) => getCell(worksheet, Number(first) - 1 + row, column!.charCodeAt(0) - 65)?.value,
		);
	};
	return Object.fromEntries(
		[...xml.matchAll(/<c:ser>[\s\S]*?<\/c:ser>/gu)].map(([part]) => [
			/<c:idx val="(\d+)"/u.exec(part)![1]!,
			{
				name: read(/<c:tx>[\s\S]*?<\/c:tx>/u.exec(part)![0])[0],
				values: read(/<c:val>[\s\S]*?<\/c:val>/u.exec(part)![0]),
			},
		]),
	);
}

/** Saves in the session: the live order stays, and file and workbook say what the live data says. */
async function saveShared(handler: PptxHandler, slides: PptxSlide[], options = SHARED) {
	const order = names(chartOf(slides));
	const bytes = await handler.save(slides, options);
	const live = chartOf(slides);
	expect(names(live)).toEqual(order);
	await expectSaved(bytes, live);
	return bytes;
}

async function expectSaved(bytes: Uint8Array, live: PptxChartData) {
	const { chart } = await reopen(bytes);
	expect(described(chart)).toEqual(described(live));
	expect(await workbookColumns(bytes)).toEqual(
		Object.fromEntries(live.series.map(({ idx, name, values }) => [idx, { name, values }])),
	);
	return chart;
}

/** The chart after a shared save that joined the columns of A and C around the line of B. */
async function joined() {
	const opened = await openChart();
	byName(opened.chart, 'B').seriesChartType = 'line';
	const bytes = await saveShared(opened.handler, opened.slides);
	expect(names((await reopen(bytes)).chart)).toEqual(['A', 'C', 'B']);
	return { ...opened, bytes };
}

describe('a chart whose groups a shared session joined', () => {
	it('keeps the order of the live data over three saves in a row', async () => {
		const { handler, slides, bytes } = await joined();
		const before = JSON.stringify(chartOf(slides).series);
		const again = await saveShared(handler, slides);
		const third = await saveShared(handler, slides);
		expect(JSON.stringify(chartOf(slides).series)).toBe(before);
		const part = async (from: Uint8Array) =>
			(await JSZip.loadAsync(from)).file('ppt/charts/chart1.xml')!.async('string');
		expect(await part(again)).toBe(await part(bytes));
		expect(await part(third)).toBe(await part(bytes));
	});

	it.each(['A', 'B', 'C'])('puts every kind of edit of %s on that series', async (name) => {
		const { handler, slides } = await joined();
		const target = () => byName(chartOf(slides), name);
		target().values = [70, 80];
		await saveShared(handler, slides);
		target().color = '#123456';
		await saveShared(handler, slides);
		target().dataLabelOptions = {
			showVal: true,
			dataLabelsRange: { formula: 'Sheet1!$G$2:$G$3', cache: ['p', 'q'] },
		};
		await saveShared(handler, slides);
		const { idx } = target();
		target().name = `${name} renamed`;
		await saveShared(handler, slides);
		expect(chartOf(slides).series.find((series) => series.idx === idx)!.name).toBe(
			`${name} renamed`,
		);
	});

	it('hides the legend entry of the series picked in the live data', async () => {
		const { handler, slides } = await joined();
		const chart = chartOf(slides);
		chart.style = { ...chart.style, legendEntries: [{ index: 2, deleted: true }] };
		await saveShared(handler, slides);
		expect(described(chartOf(slides))[2]!.hidden).toBe(true);
	});

	it('adds and removes series by their place in the live data', async () => {
		const { handler, slides } = await joined();
		const element = elementOf(slides);
		element.chartData = chartDataAddSeries(chartOf(slides), { name: 'D', values: [9, 10] });
		await saveShared(handler, slides);
		expect(names(chartOf(slides))).toEqual(['A', 'B', 'C', 'D']);
		element.chartData = chartDataRemoveSeries(chartOf(slides), 1);
		await saveShared(handler, slides);
		expect(names(chartOf(slides))).toEqual(['A', 'C', 'D']);
	});

	it('turns B back into a column and into a line again', async () => {
		const { handler, slides } = await joined();
		delete byName(chartOf(slides), 'B').seriesChartType;
		await saveShared(handler, slides);
		byName(chartOf(slides), 'B').values = [30, 40];
		await saveShared(handler, slides);
		byName(chartOf(slides), 'B').seriesChartType = 'line';
		await saveShared(handler, slides);
		byName(chartOf(slides), 'C').values = [50, 60];
		await saveShared(handler, slides);
	});

	it('saves the data undo brings back from the state it was made in', async () => {
		const opened = await openChart();
		const { handler } = opened;
		const original = opened.slides.map(cloneSlide);
		byName(chartOf(opened.slides), 'B').seriesChartType = 'line';
		await saveShared(handler, opened.slides);
		const converted = opened.slides.map(cloneSlide);
		byName(chartOf(opened.slides), 'C').values = [50, 60];
		await saveShared(handler, opened.slides);
		const undone = converted.map(cloneSlide);
		await saveShared(handler, undone);
		expect(byName(chartOf(undone), 'C').values).toEqual([5, 6]);
		await saveShared(handler, original);
		await saveShared(handler, opened.slides);
	});

	it('takes the order of the file in the first edited save after the session', async () => {
		const { handler, slides } = await joined();
		byName(chartOf(slides), 'B').values = [30, 40];
		const bytes = await handler.save(slides);
		expect(names(chartOf(slides))).toEqual(['A', 'C', 'B']);
		await expectSaved(bytes, chartOf(slides));
		byName(chartOf(slides), 'C').values = [50, 60];
		await expectSaved(await handler.save(slides), chartOf(slides));
	});

	it('works the same for a file that already lists the line last', async () => {
		const first = await joined();
		const { handler, slides, chart } = await reopen(first.bytes);
		expect(names(chart)).toEqual(['A', 'C', 'B']);
		delete byName(chart, 'B').seriesChartType;
		await saveShared(handler, slides);
		for (const name of ['A', 'B', 'C']) {
			byName(chartOf(slides), name).values = [name.charCodeAt(0), 1];
			await saveShared(handler, slides);
		}
	});
});

describe('the shared session flag', () => {
	it('is needed to keep the live order', async () => {
		const { handler, slides, chart } = await openChart();
		byName(chart, 'B').seriesChartType = 'line';
		await expectSaved(await handler.save(slides), chartOf(slides));
		expect(names(chartOf(slides))).toEqual(['A', 'C', 'B']);
	});

	it('leaves the groups apart where series share an index', async () => {
		const opened = await openChart();
		const zip = await JSZip.loadAsync(await opened.handler.save(opened.slides));
		const path = 'ppt/charts/chart1.xml';
		const xml = await zip.file(path)!.async('string');
		zip.file(path, xml.replace('<c:idx val="2"/>', '<c:idx val="0"/>'));
		const { handler, slides, chart } = await reopen(
			await zip.generateAsync({ type: 'uint8array' }),
		);
		byName(chart, 'B').seriesChartType = 'line';
		const saved = await reopen(await handler.save(slides, SHARED));
		expect(names(chartOf(slides))).toEqual(['A', 'B', 'C']);
		expect(names(saved.chart)).toEqual(['A', 'B', 'C']);
		expect(saved.chart.series.map(({ values }) => values)).toEqual([
			[1, 2],
			[3, 4],
			[5, 6],
		]);
	});
});
