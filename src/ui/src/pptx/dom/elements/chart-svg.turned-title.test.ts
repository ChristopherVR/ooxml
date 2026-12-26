// @vitest-environment happy-dom
import type { ChartPptxElement, PptxChartData } from 'ooxml-core/pptx';
import { buildChartViewModel } from '../../index';
import { describe, expect, it } from 'vitest';

import { renderChartViewModelSvg } from './chart-svg';

function title(direction: 'vert' | 'wordArtVert'): SVGTextElement {
	const chartData = {
		chartType: 'bar',
		title: 'Sales',
		categories: ['Direct', 'Partner'],
		series: [{ name: 'Share', values: [60, 40] }],
		style: { hasTitle: true },
		elementFormats: { title: { text: { direction } } },
	} as PptxChartData;
	const element = { id: 'c', type: 'chart', x: 0, y: 0, width: 400, height: 300, chartData };
	const svg = renderChartViewModelSvg(
		document,
		buildChartViewModel(element as ChartPptxElement),
		'none',
	);
	return svg.querySelector<SVGTextElement>('[data-chart-part="title"]')!;
}

describe('renderChartViewModelSvg: turned title', () => {
	it('turns the title node', () => {
		expect(title('vert').getAttribute('transform')).toMatch(/^rotate\(90, /u);
	});

	it('stacks the letters of the title node', () => {
		const style = title('wordArtVert').getAttribute('style') ?? '';
		expect(style).toContain('writing-mode: vertical-lr');
		expect(style).toContain('text-orientation: upright');
	});
});
