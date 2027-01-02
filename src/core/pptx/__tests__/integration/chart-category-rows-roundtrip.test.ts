import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxChartData } from '../../core/types/chart';
import type { ChartPptxElement } from '../../core/types/elements';
import {
	chartGridAddCategory,
	chartGridRemoveCategory,
	chartGridSetCategoryLabel,
} from '../../core/utils/chart-grid-operations';
import { renderStaticChart } from '../../converter/static-chart';

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr'];
/** Two parent levels as Office writes them: a name stands in the first row it covers. */
const PARENTS = [
	['Q1', '', '', 'Q2'],
	['2025', '', '2026', ''],
];

const chartOf = (data: { slides: { elements: { type: string }[] }[] }) =>
	data.slides[0]!.elements.find(({ type }) => type === 'chart') as ChartPptxElement & {
		chartData: PptxChartData;
	};

async function open(bytes: Uint8Array) {
	const handler = new PptxHandler();
	return { handler, data: await handler.load(new Uint8Array(bytes).buffer) };
}

/** A deck with one chart whose part names its parents once. */
async function deck(kind: 'bar' | 'sunburst' | 'treemap') {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	data.slides.push(
		createSlide('Blank')
			.addChart(
				kind,
				{
					categories: MONTHS,
					categoryLevels: [MONTHS, ...PARENTS],
					series: [{ name: 'Sales', values: [1, 2, 3, 4] }],
				},
				{ x: 50, y: 50, width: 500, height: 300 },
			)
			.build(),
	);
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	const part = Object.keys(zip.files).find((name) =>
		/\/(?:charts|extendedCharts)\/chart\d+\.xml$/u.test(name),
	)!;
	const point = (text: string, index: number) =>
		text &&
		(kind === 'bar'
			? `<c:pt idx="${index}"><c:v>${text}</c:v></c:pt>`
			: `<cx:pt idx="${index}">${text}</cx:pt>`);
	const levels = [MONTHS, ...PARENTS]
		.map((level) => level.map(point).join(''))
		.map((points) =>
			kind === 'bar' ? `<c:lvl>${points}</c:lvl>` : `<cx:lvl ptCount="4">${points}</cx:lvl>`,
		)
		.join('');
	const xml = (await zip.file(part)!.async('string')).replace(
		kind === 'bar' ? /<c:lvl>.*<\/c:lvl>/su : /(?<=<cx:strDim[^>]*>)<cx:lvl.*?(?=<\/cx:strDim>)/su,
		levels,
	);
	expect(xml).toContain(levels);
	zip.file(part, xml);
	return { bytes: await zip.generateAsync({ type: 'uint8array' }), part };
}

/** The rows the data shows: the leaf, its parents (a blank one repeats the row above), the value. */
function rows(data: PptxChartData): string[] {
	const names = (data.categoryLevels ?? []).map((level, depth) => {
		let parent = '';
		return data.categories.map((_, row) => {
			parent = level[row] || parent;
			return depth ? parent : (level[row] ?? '');
		});
	});
	return data.categories.map((_, row) =>
		[...names.map((level) => level[row]), data.series[0]!.values[row]].join(' '),
	);
}

const remove =
	(...at: number[]) =>
	(data: PptxChartData) =>
		at.reduce((next, row) => chartGridRemoveCategory(next, row)!, data);
const ALL = ['Jan Q1 2025 1', 'Feb Q1 2025 2', 'Mar Q1 2026 3', 'Apr Q2 2026 4'];
const EDITS: [string, (data: PptxChartData) => PptxChartData, string[]][] = [
	[
		'a renamed category',
		(d) => chartGridSetCategoryLabel(d, 0, 'X')!,
		['X Q1 2025 1', ...ALL.slice(1)],
	],
	['an added category', (d) => chartGridAddCategory(d)!, [...ALL, 'Cat 5 Q2 2026 0']],
	['the first row of two parents removed', remove(0), ALL.slice(1)],
	['the first row of one parent removed', remove(2), [ALL[0]!, ALL[1]!, ALL[3]!]],
	['the last row and its parent removed', remove(3), ALL.slice(0, 3)],
	['a whole parent removed', remove(0, 0), ALL.slice(2)],
];

describe.each(['bar', 'sunburst', 'treemap'] as const)('category rows of a %s chart', (kind) => {
	it.each(EDITS)('shows, saves and reopens %s alike', async (_name, edit, expected) => {
		const { bytes } = await deck(kind);
		const { handler, data } = await open(bytes);
		expect(rows(chartOf(data).chartData)).toEqual(ALL);

		const slides = structuredClone(data.slides);
		const chart = chartOf({ slides });
		chart.chartData = edit(chart.chartData);
		expect(rows(chart.chartData)).toEqual(expected);
		const shown = renderStaticChart(chart, undefined);

		const reopened = chartOf((await open(await handler.save(slides))).data);
		expect(rows(reopened.chartData)).toEqual(expected);
		expect(renderStaticChart(reopened, undefined)).toBe(shown);

		// The slides from before the edit, as undo brings them back, save the chart as it was.
		const undone = chartOf((await open(await handler.save(data.slides))).data);
		expect(rows(undone.chartData)).toEqual(ALL);
	});
});

it('keeps a parent of a renamed category where the file names it', async () => {
	const { bytes, part } = await deck('bar');
	const { handler, data } = await open(bytes);
	const chart = chartOf(data);
	chart.chartData = chartGridSetCategoryLabel(chart.chartData, 1, 'X')!;
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	const xml = await zip.file(part)!.async('string');
	expect(xml.match(/<c:v>(?:Q1|Q2|2025|2026)</gu)).toHaveLength(4);
});

it('keeps the rows of a sunburst that lack a leaf or a value', async () => {
	const { bytes, part } = await deck('sunburst');
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file(part)!.async('string');
	zip.file(
		part,
		xml
			.replace('<cx:pt idx="1">Feb</cx:pt>', '')
			.replace(/(<cx:numDim.*)<cx:pt idx="2">3<\/cx:pt>/su, '$1'),
	);
	const { handler, data } = await open(await zip.generateAsync({ type: 'uint8array' }));
	const chart = chartOf(data);
	expect(chart.chartData.series[0]).toMatchObject({
		values: [1, 2, 0, 4],
		blanks: [false, false, true, false],
	});
	chart.chartData = chartGridRemoveCategory(chart.chartData, 0)!;
	const reopened = chartOf((await open(await handler.save(data.slides))).data).chartData;
	expect(rows(reopened)).toEqual([' Q1 2025 2', 'Mar Q1 2026 0', 'Apr Q2 2026 4']);
	expect(reopened.series[0]!.blanks).toEqual([false, true, false]);
});
