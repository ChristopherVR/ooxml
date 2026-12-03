import { rect, text } from './chart-svg-util';
import type { ChartViewModel } from './chart-view';
import { chartTextWidth, type ChartSvgOptions } from './chart-svg-text-metrics';
import { extentOf } from '../extent';
import { niceScale } from './chart-scale';

export const calcChartPlaceholder = (type: ChartViewModel['type']): boolean =>
	type === 'waterfall' || type === 'treemap' || type === 'sunburst';

export function calcChartPlaceholderSvg(
	width: number,
	height: number,
	options: ChartSvgOptions,
): string {
	const attrs = {
		anchor: 'middle',
		family: 'Liberation Serif, Times New Roman, serif',
		size: 13,
		fill: '#000000',
	} as const;
	const first = 'One or more chart types are unsupported in this version';
	const messageWidth = chartTextWidth(first, attrs, options);
	return (
		rect((width - messageWidth) / 2, height / 2 - 15, messageWidth, 30, '#FFFFFF') +
		text(width / 2, height / 2 - 3, first, attrs) +
		text(width / 2, height / 2 + 12, 'of LibreOffice', attrs)
	);
}

/** Calc keeps the source-series axes visible around an unsupported waterfall. */
export function calcWaterfallAxes(model: ChartViewModel): ChartViewModel {
	const axis = model.axes?.value?.source;
	if (
		axis?.scaling.min !== undefined ||
		axis?.scaling.max !== undefined ||
		axis?.majorUnit !== undefined
	)
		return model;
	const values = model.series.flatMap(({ values }) =>
		values.filter((value): value is number => value !== null),
	);
	if (!values.length) return model;
	const { min, max } = extentOf(values);
	return { ...model, valueAxis: { ...niceScale(min, max), percent: false } };
}
