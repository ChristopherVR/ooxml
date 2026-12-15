/** Fresh charts for pptx-chart-templates.ps1. Run with Bun from a built workspace.
 * Read Office's copy back here because ChartEx Series.Values is empty in COM. */
import { deepStrictEqual, ok, strictEqual } from 'node:assert';
import { readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';

import { createChartElement, PptxHandler } from 'ooxml-core/pptx';
import type { ChartPptxElement, PptxChartData, PptxChartType } from 'ooxml-core/pptx';
import {
	PresentationBuilder,
	STANDARD_LAYOUTS,
} from '../../core/pptx/core/builders/sdk/PresentationBuilder';
import {
	createDefaultChartElement,
	GROUPED_INSERT_CHART_KINDS,
	INSERT_CHART_GROUPINGS,
	INSERT_CHART_TYPES,
} from '../src/pptx/render/insert-chart';

const folder = process.argv[2];
if (!folder) throw new Error('Pass an output directory.');
const verify = process.argv.includes('--verify');
const box = { x: 40, y: 30, width: 660, height: 380 };

function charts(): ChartPptxElement[] {
	const result: ChartPptxElement[] = [];
	for (const { id } of INSERT_CHART_TYPES) {
		if (GROUPED_INSERT_CHART_KINDS.includes(id)) {
			for (const { id: grouping } of INSERT_CHART_GROUPINGS)
				result.push(createDefaultChartElement(id, box, { title: `${id}-${grouping}`, grouping }));
		} else result.push(createDefaultChartElement(id, box, { title: id }));
	}
	// The SDK also authors families outside Insert Chart's menu.
	const extra: Record<string, PptxChartType> = {
		ofPie: 'ofPie',
		barOfPie: 'ofPie',
		bubble: 'bubble',
		radar: 'radar',
		stock: 'stock',
		bar3D: 'bar3D',
		column3D: 'bar3D',
		line3D: 'line3D',
		pie3D: 'pie3D',
		area3D: 'area3D',
		surface: 'surface',
		combo: 'combo',
		waterfall: 'waterfall',
	};
	for (const [title, kind] of Object.entries(extra)) {
		const series = [{ name: 'A', values: [4, 5, 6] }];
		if (kind === 'stock' || kind === 'surface')
			series.push({ name: 'B', values: [1, 2, 3] }, { name: 'C', values: [3, 3, 4] });
		if (kind === 'combo') series.push({ name: 'B', values: [2, 4, 1] });
		const element = createChartElement(
			kind,
			{
				categories: kind === 'bubble' ? ['1', '2', '3'] : ['Q1', 'Q2', 'Q3'],
				series,
				title,
				hasLegend: true,
			},
			box,
		);
		const data = element.chartData!;
		if (kind === 'bar3D') data.barDirection = title === 'column3D' ? 'col' : 'bar';
		if (kind === 'ofPie') data.ofPieOptions = { ofPieType: title === 'ofPie' ? 'pie' : 'bar' };
		if (kind === 'combo') {
			data.series[0]!.seriesChartType = 'bar';
			data.series[1]!.seriesChartType = 'line';
		}
		result.push(element);
	}
	return result;
}

function savedContent(chart: PptxChartData) {
	const xy = chart.chartType === 'scatter' || chart.chartType === 'bubble';
	return {
		title: chart.title,
		type: chart.chartType,
		grouping: chart.grouping ?? 'clustered',
		direction: chart.barDirection ?? 'col',
		ofPieType: chart.ofPieOptions?.ofPieType,
		categories: xy ? (chart.series[0]?.xValues ?? chart.categories.map(Number)) : chart.categories,
		series: chart.series.map(({ name, values, histogramOptions, seriesChartType }) => ({
			name,
			values,
			histogramLayout: histogramOptions?.layout,
			plot: chart.chartType === 'combo' ? seriesChartType : undefined,
		})),
	};
}
const files: string[] = [];
let count = 0;
for (const layout of STANDARD_LAYOUTS) {
	const name = `template-${layout.type}`;
	const items = charts();
	if (!verify) {
		const { handler, data, createSlide } = await PresentationBuilder.create();
		for (const item of items) {
			const slide = createSlide(layout.name).build();
			slide.elements.push(item);
			data.slides.push(slide);
		}
		await writeFile(join(folder, `${name}.pptx`), await handler.save(data.slides));
		files.push(name);
	}
	const path = join(folder, `${name}${verify ? '.office' : ''}.pptx`);
	const reloaded = await new PptxHandler().load(new Uint8Array(await readFile(path)));
	strictEqual(reloaded.slides.length, items.length, name);
	for (const [index, item] of items.entries()) {
		const actual = reloaded.slides[index]!.elements.find((el) => el.type === 'chart')?.chartData;
		const label = `${name}: ${item.chartData!.title}`;
		ok(actual, label);
		deepStrictEqual(savedContent(actual), savedContent(item.chartData!), label);
		count++;
	}
}
if (!verify) await writeFile(join(folder, 'templates.json'), JSON.stringify(files));
console.log(
	`Verified ${count} charts on ${STANDARD_LAYOUTS.length} layouts after ${verify ? 'PowerPoint' : 'SDK'} save.`,
);
