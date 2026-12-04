import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../index';
import type { ChartPptxElement, PptxChartStyleDefinition } from '../../index';
import { requireFixture } from '../require-fixture';

/**
 * Charts of a deck mostly share a few chart styles (`ppt/charts/style*.xml`): the runtime resolves
 * each distinct style once per load and theme state (`parsed-part-cache`) and gives every chart its
 * own copy. Here every chart of the PowerPoint-authored deck is given the first chart's style.
 */
const FIXTURE = requireFixture(
	fileURLToPath(new URL('../fixtures/e2e/chart-data-fidelity.pptx', import.meta.url)),
);

interface Runtime {
	themeColorMap: Record<string, string>;
	parseChartStyleDefinitionPart(
		chartPartPath: string,
	): Promise<PptxChartStyleDefinition | undefined>;
}

async function deck(sameStyle: boolean): Promise<ArrayBuffer> {
	const zip = await JSZip.loadAsync(readFileSync(FIXTURE));
	if (sameStyle) {
		const style = await zip.file('ppt/charts/style1.xml')!.async('string');
		for (const index of [2, 3, 4]) zip.file(`ppt/charts/style${index}.xml`, style);
	}
	return zip.generateAsync({ type: 'arraybuffer' });
}

async function load(sameStyle: boolean) {
	const handler = new PptxHandler();
	const data = await handler.load(await deck(sameStyle));
	const charts = data.slides
		.flatMap((slide) => slide.elements)
		.filter((element): element is ChartPptxElement => element.type === 'chart')
		.map((element) => element.chartData!);
	return { charts, runtime: (handler as unknown as { runtime: Runtime }).runtime };
}

describe('shared chart style definitions', () => {
	it('gives every chart with the same style its own copy of the same resolution', async () => {
		const original = await load(false);
		const first = original.charts.find((chart) => chart.chartPartPath === 'ppt/charts/chart1.xml');
		expect(first?.chartStyleDefinition).toBeDefined();
		const { charts } = await load(true);
		expect(charts.length).toBeGreaterThan(1);
		for (const chart of charts)
			expect(chart.chartStyleDefinition).toEqual(first!.chartStyleDefinition);
		expect(charts[1]!.chartStyleDefinition).not.toBe(charts[0]!.chartStyleDefinition);
		const [name] = Object.keys(
			charts[0]!.chartStyleDefinition!,
		) as (keyof PptxChartStyleDefinition)[];
		charts[0]!.chartStyleDefinition![name!] = { color: '#123456' };
		expect(charts[1]!.chartStyleDefinition).toEqual(first!.chartStyleDefinition);
	});

	it('resolves a shared style again under another theme', async () => {
		const { charts, runtime } = await load(true);
		const path = charts[0]!.chartPartPath!;
		const before = await runtime.parseChartStyleDefinitionPart(path);
		expect(before).toEqual(charts[0]!.chartStyleDefinition);
		const theme = runtime.themeColorMap;
		runtime.themeColorMap = Object.fromEntries(Object.keys(theme).map((key) => [key, '#123456']));
		const after = await runtime.parseChartStyleDefinitionPart(path);
		runtime.themeColorMap = theme;
		expect(after).not.toEqual(before);
		expect(await runtime.parseChartStyleDefinitionPart(path)).toEqual(before);
	});
});
