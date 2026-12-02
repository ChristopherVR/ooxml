import { text } from './chart-svg-util';
import type { ChartViewModel } from './chart-view';

export const calcChartPlaceholder = (type: ChartViewModel['type']): boolean =>
	type === 'waterfall' || type === 'treemap' || type === 'sunburst';

export function calcChartPlaceholderSvg(width: number, height: number): string {
	const attrs = {
		anchor: 'middle',
		family: 'Times New Roman, serif',
		size: 12,
		fill: '#000000',
	} as const;
	const first = 'One or more chart types are unsupported in this version';
	return (
		text(width / 2, height / 2, first, attrs) +
		text(width / 2, height / 2 + 13, 'of LibreOffice', attrs)
	);
}
