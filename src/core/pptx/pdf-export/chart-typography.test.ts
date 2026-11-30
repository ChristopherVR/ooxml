import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import type { ChartPptxElement, PptxData } from '../core/types';
import { exportPptxPdf } from './index';

it('keeps the authored title, legend, and axis label typography in PDF text', async () => {
	const chart: ChartPptxElement = {
		id: 'chart',
		type: 'chart',
		x: 40,
		y: 80,
		width: 640,
		height: 540,
		chartData: {
			title: 'Quarterly Performance',
			chartType: 'bar',
			categories: ['Q1', 'Q2'],
			series: [
				{ name: 'Revenue', values: [100, 125] },
				{ name: 'Costs', values: [60, 70] },
			],
			style: {
				titleFontFamily: 'Aptos',
				titleFontSize: 18.62,
				titleFontColor: '#595959',
				hasLegend: true,
				legendPosition: 'b',
				legendTextStyle: { fontFamily: 'Aptos', fontSize: 11.97, color: '#595959' },
			},
			axes: [
				{ axisType: 'catAx', fontFamily: 'Aptos', fontSize: 11.97, fontColor: '#595959' },
				{ axisType: 'valAx', fontFamily: 'Aptos', fontSize: 11.97, fontColor: '#595959' },
			],
		},
	};
	const deck: PptxData = {
		width: 1280,
		height: 720,
		slides: [{ id: 'chart-slide', rId: 'rId1', slideNumber: 1, elements: [chart] }],
	};
	const { bytes, report } = await exportPptxPdf(deck);
	const page = await (await openPdf(bytes)).page(0);
	expect(report.omitted).toEqual([]);
	expect(page.images).toEqual([]);
	for (const [text, size] of [
		['Quarterly Performance', 18.62],
		['Revenue', 11.97],
		['Costs', 11.97],
		['Q1', 11.97],
		['0', 11.97],
	] as const) {
		const span = page.spans.find((candidate) => candidate.text === text);
		expect(span, text).toMatchObject({ color: '#595959' });
		expect(span?.fontSize, text).toBeCloseTo(size);
	}
});
