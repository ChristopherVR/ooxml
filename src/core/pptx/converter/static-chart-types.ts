import type { PptxElement } from '../core/types/elements';

const STATIC_CHART_TYPES: ReadonlySet<string> = new Set([
	'bar',
	'bar3D',
	'combo',
	'line',
	'line3D',
	'area',
	'area3D',
	'pie',
	'pie3D',
	'ofPie',
	'doughnut',
	'scatter',
	'bubble',
	'radar',
	'stock',
	'surface',
	'waterfall',
	'histogram',
	'treemap',
	'sunburst',
	'funnel',
	'boxWhisker',
	'regionMap',
]);

/** Whether `renderStaticChart` (loaded on demand, it is large) can draw this element. */
export const usesStaticChart = (element: PptxElement): boolean =>
	element.type === 'chart' && STATIC_CHART_TYPES.has(element.chartData?.chartType ?? '');
