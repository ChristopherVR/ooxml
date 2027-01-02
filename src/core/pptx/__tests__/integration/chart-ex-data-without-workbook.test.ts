import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { updateChart } from '../../automation/tools/chart-tools';
import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import * as sdk from '../../core/builders/sdk/chart-operations';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxChartData, PptxChartDataEditRefusal } from '../../core/types/chart';
import type { ChartPptxElement } from '../../core/types/elements';
import type { PptxSlide } from '../../core/types';
import { chartDataEditRefusal } from '../../core/utils/chart-data-edit-refusal';
import { chartDataApplySheetEdits } from '../../core/utils/chart-data-sheet';
import {
	chartGridAddCategory,
	chartGridAddSeries,
	chartGridRemoveCategory,
	chartGridSetCategoryLabel,
	chartGridSetCellValue,
} from '../../core/utils/chart-grid-operations';
import { recordChartStructureEdit } from '../../core/utils/chart-data-utils';

// A ChartEx chart keeps its cells in a workbook. Without one an edit is saved as literal data;
// where the deck only links to it, or lost it, the edit is refused when it is made.

const LEAVES = ['a', 'b', 'c', 'd'];
const REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package';
type Source = 'none' | 'linked' | 'missing' | 'unsupported';
const CASES: [Source, PptxChartDataEditRefusal][] = [
	['linked', 'linkedWorkbook'],
	['missing', 'missingWorkbook'],
	['unsupported', 'unsupportedContent'],
];

const chartOf = (slides: readonly PptxSlide[]) =>
	slides[0]!.elements.find(({ type }) => type === 'chart') as ChartPptxElement & {
		chartData: PptxChartData;
	};

async function open(bytes: Uint8Array) {
	const handler = new PptxHandler();
	return { handler, data: await handler.load(new Uint8Array(bytes).buffer) };
}

/** A deck with a sunburst that refers to cells of a workbook it has, links to, or does not hold. */
async function deck(source: Source) {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	data.slides.push(
		createSlide('Blank')
			.addChart(
				'sunburst',
				{
					title: 'Sales',
					categories: LEAVES,
					categoryLevels: [LEAVES, ['P', 'P', 'Q', 'Q']],
					series: [{ name: 'S', values: [1, 2, 3, 4] }],
				},
				{ x: 50, y: 50, width: 500, height: 300 },
			)
			.build(),
	);
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	const part = Object.keys(zip.files).find((name) =>
		/\/extendedCharts\/chart\d+\.xml$/u.test(name),
	)!;
	const external = source === 'linked' || source === 'missing';
	const xml = (await zip.file(part)!.async('string'))
		.replace(/<cx:externalData.*?(?:\/>|<\/cx:externalData>)/su, '')
		.replace(
			/<cx:chartData>/u,
			`$&${external ? '<cx:externalData xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdData"/>' : ''}`,
		)
		.replace(/(<cx:strDim[^>]*>)(?:<cx:f.*?<\/cx:f>)?/su, '$1<cx:f>Sheet1!$$A$$2:$$B$$5</cx:f>')
		.replace(/(<cx:numDim[^>]*>)(?:<cx:f.*?<\/cx:f>)?/su, '$1<cx:f>Sheet1!$$C$$2:$$C$$5</cx:f>')
		.replace(/<\/cx:plotArea>/u, source === 'unsupported' ? '<cx:future/>$&' : '$&');
	zip.file(part, xml);
	if (external) {
		const target =
			source === 'linked'
				? 'Target="file:///C:/data.xlsx" TargetMode="External"'
				: 'Target="../embeddings/gone.xlsx"';
		zip.file(
			part.replace(/([^/]+)$/u, '_rels/$1.rels'),
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdData" Type="${REL_TYPE}" ${target}/></Relationships>`,
		);
	}
	return { bytes: await zip.generateAsync({ type: 'uint8array' }), part };
}

const partOf = async (bytes: Uint8Array, part: string) =>
	(await JSZip.loadAsync(bytes)).file(part)!.async('string');
const references = (xml: string) =>
	[...xml.matchAll(/<cx:f[^>]*>([^<]*)/gu)].map(([, formula]) => formula);
const shown = (data: PptxChartData) => ({
	categories: data.categories,
	parents: data.categoryLevels?.[1],
	values: data.series.map(({ values }) => values),
});

const EDITS: [string, (data: PptxChartData) => PptxChartData | null, string[]][] = [
	['rename', (data) => chartGridSetCategoryLabel(data, 0, 'x'), ['Sheet1!$C$2:$C$5']],
	['add', chartGridAddCategory, []],
	['remove', (data) => chartGridRemoveCategory(data, 1), []],
	['value', (data) => chartGridSetCellValue(data, 0, 0, '9'), ['Sheet1!$A$2:$B$5']],
];

describe('a ChartEx chart whose cell references have no workbook', () => {
	it.each(EDITS)('saves the edit as literal data: %s', async (_name, edit, kept) => {
		const { bytes, part } = await deck('none');
		for (const sharedSession of [false, true]) {
			const { handler, data } = await open(bytes);
			const slides = structuredClone(data.slides);
			const chart = chartOf(slides);
			expect(chartDataEditRefusal(chart.chartData)).toBeUndefined();
			chart.chartData = edit(chart.chartData)!;
			const expected = shown(chart.chartData);
			const saved = await handler.save(slides, { sharedSession });
			expect(references(await partOf(saved, part))).toEqual(kept);
			const reopened = await open(saved);
			expect(shown(chartOf(reopened.data.slides).chartData)).toEqual(expected);

			// Undo brings the data from before the edit back, and a further edit saves too.
			const undone = await open(await handler.save(data.slides, { sharedSession }));
			expect(shown(chartOf(undone.data.slides).chartData).categories).toEqual(LEAVES);
			const again = chartOf(reopened.data.slides);
			again.chartData = chartGridAddCategory(again.chartData)!;
			const last = await open(await reopened.handler.save(reopened.data.slides));
			expect(shown(chartOf(last.data.slides).chartData)).toEqual(shown(again.chartData));
		}
	});

	it('leaves the references of a chart that is not edited', async () => {
		const { bytes, part } = await deck('none');
		const { handler, data } = await open(bytes);
		const before = await partOf(bytes, part);
		expect(await partOf(await handler.save(data.slides), part)).toBe(before);
	});
});

describe.each(CASES)('a ChartEx chart with a %s workbook or part', (source, reason) => {
	it('refuses every edit of its data and can still be saved', async () => {
		const { bytes, part } = await deck(source);
		const { handler, data } = await open(bytes);
		const chart = chartOf(data.slides);
		const before = structuredClone(chart.chartData);
		expect(chartDataEditRefusal(chart.chartData)).toBe(reason);
		for (const [, edit] of EDITS) expect(edit(chart.chartData)).toBeNull();
		expect(chartGridAddSeries(chart.chartData)).toBeNull();
		expect(
			chartDataApplySheetEdits(chart.chartData, [
				{ kind: 'series-name', series: 0, name: 'T' },
				{ kind: 'add-category' },
			]),
		).toBeNull();
		for (const edit of [
			() => sdk.addChartCategory(chart, 'e'),
			() => sdk.removeChartCategory(chart, 0),
			() => sdk.setChartCategories(chart, ['x', 'b', 'c', 'd']),
			() => sdk.addChartSeries(chart, { name: 'T', values: [1] }),
			() => sdk.removeChartSeries(chart, 0),
			() => sdk.updateChartSeriesValues(chart, 0, [4, 3, 2, 1]),
			() => sdk.updateChartDataPoint(chart, 0, 0, 9),
			// The title is not changed either: a refused call does nothing.
			() =>
				updateChart({ pptxData: data } as Parameters<typeof updateChart>[0], {
					slideIndex: 0,
					elementId: chart.id,
					title: 'New',
					categories: ['x'],
				}),
		])
			expect(edit).toThrow('of this chart');
		expect(chart.chartData).toEqual(before);
		expect(await partOf(await handler.save(data.slides), part)).toBe(await partOf(bytes, part));
	});

	it('names the chart and the way out when an edit from elsewhere reaches the save', async () => {
		const { bytes, part } = await deck(source);
		const { handler, data } = await open(bytes);
		// A peer without the check edits the data, and its copy does not carry the reason.
		const slides = structuredClone(data.slides);
		const chart = chartOf(slides).chartData;
		delete chart.dataEditRefusal;
		chart.categories.pop();
		chart.categoryLevels!.forEach((level) => level.pop());
		chart.series[0]!.values.pop();
		recordChartStructureEdit(chart, { kind: 'remove-category', category: 3 });
		await expect(handler.save(slides, { sharedSession: true })).rejects.toThrow(
			/^The sunburst chart "Sales" cannot be saved as edited\. .* Undo the last edits of it/u,
		);
		// Nothing was written: with the edit undone the deck saves as it was.
		expect(await partOf(await handler.save(data.slides), part)).toBe(await partOf(bytes, part));
	});
});
