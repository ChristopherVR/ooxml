/**
 * Changing a loaded chart's 1904 date system (`c:chartSpace/c:date1904`): the model's
 * `date1904` is written over the authored flag, inserted as the chart space's first child when
 * the part had none, and left alone when the model keeps the authored value.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';
import type { ChartPptxElement } from '../../index';
import { requireFixture } from '../require-fixture';

const FIXTURE = requireFixture(
	fileURLToPath(new URL('../fixtures/e2e/chart-data-fidelity.pptx', import.meta.url)),
);
const CHART_PATH = 'ppt/charts/chart3.xml';

const toBuffer = (bytes: Uint8Array): ArrayBuffer =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

/** The fixture with chart3's authored `c:date1904` replaced by `flag` (an empty string drops it). */
async function deck(flag: string): Promise<ArrayBuffer> {
	const zip = await JSZip.loadAsync(readFileSync(FIXTURE));
	const chart = await zip.file(CHART_PATH)!.async('string');
	expect(chart).toContain('<c:date1904 val="0"/>');
	zip.file(CHART_PATH, chart.replace('<c:date1904 val="0"/>', flag));
	return toBuffer(await zip.generateAsync({ type: 'uint8array' }));
}

function chartOf(slides: Awaited<ReturnType<PptxHandler['load']>>['slides']): ChartPptxElement {
	const chart = slides[2]?.elements.find(
		(element): element is ChartPptxElement => element.type === 'chart',
	);
	if (!chart?.chartData) throw new Error('expected a chart element on slide 3');
	return chart;
}

/** Loads `bytes`, lets `edit` change the chart, saves, and returns the part and the reload. */
async function editAndSave(bytes: ArrayBuffer, edit: (chart: ChartPptxElement) => void) {
	const handler = new PptxHandler();
	const data = await handler.load(bytes);
	edit(chartOf(data.slides));
	for (const slide of data.slides) slide.isDirty = true;
	const saved = await handler.save(data.slides);
	const xml = await (await JSZip.loadAsync(saved)).file(CHART_PATH)!.async('string');
	const reloaded = await new PptxHandler().load(toBuffer(saved));
	return { xml, date1904: chartOf(reloaded.slides).chartData!.date1904 };
}

describe('editing a loaded chart’s 1904 date system', () => {
	it('writes a changed flag in place of the authored one and reloads it', async () => {
		const on = await editAndSave(await deck('<c:date1904 val="0"/>'), (chart) => {
			expect(chart.chartData!.date1904).toBe(false);
			chart.chartData!.date1904 = true;
		});
		expect(on.xml).toMatch(/<c:date1904 val="1"\s*(?:\/>|><\/c:date1904>)/);
		expect(on.xml.match(/<c:date1904\b/g)).toHaveLength(1);
		expect(on.date1904).toBe(true);

		const off = await editAndSave(await deck('<c:date1904 val="1"/>'), (chart) => {
			chart.chartData!.date1904 = false;
		});
		expect(off.xml).toMatch(/<c:date1904 val="0"\s*(?:\/>|><\/c:date1904>)/);
		expect(off.date1904).toBe(false);
	});

	it('inserts the flag as the chart space’s first child when the part had none', async () => {
		const { xml, date1904 } = await editAndSave(await deck(''), (chart) => {
			expect(chart.chartData!.date1904).toBeUndefined();
			chart.chartData!.date1904 = true;
		});
		const space = xml.match(/<c:chartSpace\b[^>]*>([\s\S]*)<\/c:chartSpace>/)?.[1] ?? '';
		expect(space).toMatch(/^<c:date1904 val="1"\s*(?:\/>|><\/c:date1904>)/);
		expect(date1904).toBe(true);
	});

	it('leaves the authored flag alone when the model keeps it', async () => {
		const kept = await editAndSave(await deck('<c:date1904 val="1"/>'), (chart) => {
			chart.chartData!.series[0]!.values = [9, 25, 7, 31, 18];
		});
		expect(kept.xml).toMatch(/<c:date1904 val="1"\s*(?:\/>|><\/c:date1904>)/);
		expect(kept.date1904).toBe(true);

		const absent = await editAndSave(await deck(''), (chart) => {
			chart.chartData!.series[0]!.values = [9, 25, 7, 31, 18];
		});
		expect(absent.xml).not.toContain('date1904');
		expect(absent.date1904).toBeUndefined();
	});
});
