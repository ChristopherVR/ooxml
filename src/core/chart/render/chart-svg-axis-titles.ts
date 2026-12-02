import type { ChartViewModel } from './chart-view';
import { chartRichTitleSvg } from './chart-svg-title-text';
import type { ChartSvgOptions } from './chart-svg-text-metrics';
import { n, type Rect } from './chart-svg-util';

/** Reserve a band outside the tick labels for each non-overlay cartesian axis title. */
export function chartAxisTitlesSvg(model: ChartViewModel, area: Rect, options: ChartSvgOptions) {
	const plot = { ...area };
	const markup: string[] = [];
	const axes = [
		[model.axes?.category, model.horizontal ? 'l' : 'b'],
		[model.axes?.value, model.horizontal ? 'b' : 'l'],
		[model.axes?.secondary, 'r'],
	] as const;
	for (const [axis, fallback] of axes) {
		if (!axis?.title || axis.source.deleted) continue;
		const position = axis.source.position;
		const side =
			position === 'l' || position === 'r' || position === 'b' || position === 't'
				? position
				: fallback;
		const vertical = side === 'l' || side === 'r';
		const length = vertical ? plot.h : plot.w;
		const depth = vertical ? plot.w : plot.h;
		if (length <= 16 || depth <= 4) continue;
		const box = chartRichTitleSvg(axis.title, length, options, depth, 'axisTitle');
		if (!box) continue;
		const band = Math.min(depth - 4, box.height);
		const x = side === 'r' ? plot.x + plot.w - band : plot.x;
		const y = side === 'b' ? plot.y + plot.h - band : plot.y;
		const transform =
			side === 'l'
				? `translate(${n(x)} ${n(y + length)}) rotate(-90)`
				: side === 'r'
					? `translate(${n(x + band)} ${n(y)}) rotate(90)`
					: `translate(${n(x)} ${n(y)})`;
		markup.push(`<g data-chart-axis-title="${side}" transform="${transform}">${box.markup}</g>`);
		if (axis.source.title?.overlay) continue;
		if (vertical) plot.w -= band;
		else plot.h -= band;
		if (side === 'l') plot.x += band;
		if (side === 't') plot.y += band;
	}
	return { plot, markup: markup.join('') };
}
