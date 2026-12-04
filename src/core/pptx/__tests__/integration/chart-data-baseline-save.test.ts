import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';
import type { ChartPptxElement, PptxData } from '../../index';
import {
	matchesChartDataBaseline,
	type ChartDataBaseline,
} from '../../core/core/runtime/chart-data-baseline';
import { requireFixture } from '../require-fixture';

/**
 * A save tells an untouched chart from an edited one by the chart's load-time baseline
 * (`chart-data-baseline`), which keeps the embedded workbook as bytes rather than as JSON. These
 * pin that every real edit still reaches the saved package, save after save, and that an untouched
 * chart and its workbook still pass through byte for byte.
 */
const FIXTURE = requireFixture(
	fileURLToPath(new URL('../fixtures/e2e/chart-data-fidelity.pptx', import.meta.url)),
);
const CHART_PATH = 'ppt/charts/chart3.xml';
const EMBEDDING_PATH = 'ppt/embeddings/Microsoft_Excel_Worksheet2.xlsx';

function fixture(): ArrayBuffer {
	const buf = readFileSync(FIXTURE);
	return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer;
}

function barChart(data: PptxData): ChartPptxElement {
	const chart = data.slides[2]?.elements.find(
		(element): element is ChartPptxElement => element.type === 'chart',
	);
	if (!chart?.chartData) throw new Error('expected a chart element on slide 3');
	return chart;
}

async function part(bytes: Uint8Array | ArrayBuffer, path: string): Promise<Uint8Array> {
	const file = (await JSZip.loadAsync(bytes)).file(path);
	if (!file) throw new Error(`missing ${path}`);
	return file.async('uint8array');
}

async function sheetValue(bytes: Uint8Array, ref: string): Promise<string | undefined> {
	const book = await JSZip.loadAsync(await part(bytes, EMBEDDING_PATH));
	const sheet = await book.file('xl/worksheets/sheet1.xml')!.async('string');
	return new RegExp(`<c r="${ref}"[^>]*><v>([^<]*)</v></c>`, 'u').exec(sheet)?.[1];
}

describe('chart data baseline on save', () => {
	it('passes an untouched chart and its workbook through byte for byte', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(fixture());
		expect(barChart(data).chartData!.series[0]!.values).toEqual([12, 25, 7, 31, 18]);
		const saved = await handler.save(data.slides);
		for (const path of [CHART_PATH, EMBEDDING_PATH])
			expect(
				Buffer.from(await part(saved, path)).equals(Buffer.from(await part(fixture(), path))),
			).toBe(true);
	});

	it('writes each edit of the chart data, save after save', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(fixture());
		const chart = barChart(data).chartData!;
		expect(chart.chartPartPath).toBe(CHART_PATH);
		chart.series[0]!.values = [100, 200, 300, 400, 500];
		let saved = await handler.save(data.slides);
		expect(new TextDecoder().decode(await part(saved, CHART_PATH))).toContain('<c:v>300</c:v>');
		expect(await sheetValue(saved, 'B4')).toBe('300');

		// The baseline moved to the saved state: an unchanged save keeps it, a new edit writes again.
		saved = await handler.save(data.slides);
		expect(await sheetValue(saved, 'B4')).toBe('300');
		chart.series[0]!.values = [100, 200, 333, 400, 500];
		saved = await handler.save(data.slides);
		expect(await sheetValue(saved, 'B4')).toBe('333');
		const reloaded = await new PptxHandler().load(saved.slice().buffer);
		expect(barChart(reloaded).chartData!.series[0]!.values).toEqual([100, 200, 333, 400, 500]);
	});

	it('treats a chart whose embedded workbook bytes changed as edited', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(fixture());
		const chart = barChart(data).chartData!;
		const runtime = (
			handler as unknown as { runtime: { chartDataBaselines: Map<string, ChartDataBaseline> } }
		).runtime;
		const workbook = chart.externalData!.embeddedWorkbookData!;
		expect(workbook.byteLength).toBeGreaterThan(0);
		const baseline = runtime.chartDataBaselines.get(CHART_PATH);
		expect(matchesChartDataBaseline(baseline, chart)).toBe(true);
		const last = workbook.byteLength - 1;
		workbook[last] = workbook[last]! ^ 1;
		expect(matchesChartDataBaseline(baseline, chart)).toBe(false);
		workbook[last] = workbook[last]! ^ 1;
		expect(matchesChartDataBaseline(baseline, chart)).toBe(true);
	});
});
