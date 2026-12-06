import { readFileSync } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { chartColorStyleId } from '../chart/color-style';
import {
	applyDocxChartDesign,
	chartsIn,
	docxChartColorScheme,
	docxChartDesign,
	documentDrawingBlocks,
	loadDocx,
	type DocumentModel,
	type DocxChart,
} from './index';

const fixture = () =>
	new Uint8Array(readFileSync(path.join(import.meta.dirname, '__fixtures__/chart.docx')));

/** Replaces the first chart of `model` (in place) with `edit(chart)`. */
function replaceChart(model: DocumentModel, edit: (chart: DocxChart) => DocxChart): void {
	for (const block of documentDrawingBlocks(model))
		if (block.type === 'paragraph')
			for (const run of block.runs)
				if (run.image?.chart) {
					run.image.chart = edit(run.image.chart);
					return;
				}
	throw new Error('No chart');
}

const firstChart = (model: DocumentModel) => chartsIn(documentDrawingBlocks(model))[0]!;

describe('Chart Design galleries on a Word chart', () => {
	it('reports what the galleries mark as applied', async () => {
		const { model } = await loadDocx(fixture());
		const chart = firstChart(model);
		expect(chart.colorPalette).toBe(10);
		expect(docxChartDesign(chart)).toMatchObject({ colorPalette: 10, takesQuickLayout: true });
		expect(docxChartDesign({ placement: 'inline', notice: '', issues: [] })).toBeUndefined();
	});

	it('applies a Chart Styles preset and a Quick Layout through the shared edits', async () => {
		const { model } = await loadDocx(fixture());
		const styled = applyDocxChartDesign(firstChart(model), {
			kind: 'stylePreset',
			preset: 'pastel',
		});
		expect(docxChartDesign(styled)?.stylePreset).toBe('pastel');
		const laidOut = applyDocxChartDesign(styled, { kind: 'quickLayout', layout: 5 });
		expect(docxChartDesign(laidOut)?.quickLayout).toBe(5);
		expect(laidOut.chartSpace?.plotArea.dataTable).toBeDefined();
	});

	it('saves Change Colors to the chart part and its colour style part', async () => {
		const loaded = await loadDocx(fixture());
		const edited = structuredClone(loaded.model);
		replaceChart(edited, (chart) =>
			applyDocxChartDesign(chart, { kind: 'colorPalette', palette: 14 }),
		);
		expect(firstChart(edited).colorPalette).toBe(14);
		const saved = await JSZip.loadAsync(await loaded.save(edited));
		expect(chartColorStyleId(await saved.file('word/charts/colors1.xml')!.async('string'))).toBe(
			14,
		);
		const reloaded = await loadDocx(await saved.generateAsync({ type: 'uint8array' }));
		expect(docxChartDesign(firstChart(reloaded.model))?.colorPalette).toBe(14);
	});

	it('draws the Change Colors tiles in the document theme', async () => {
		const { model } = await loadDocx(fixture());
		const scheme = docxChartColorScheme(model.theme);
		expect(scheme.accent1.toUpperCase()).toBe(
			`#${model.theme!.colors.accent1!.replace('#', '')}`.toUpperCase(),
		);
		// A missing theme takes Office's default accents.
		expect(docxChartColorScheme(undefined).accent1).toMatch(/^#[0-9A-F]{6}$/iu);
	});
});
