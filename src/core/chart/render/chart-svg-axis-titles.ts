import type { ChartViewModel } from './chart-view';
import { chartTitleBox } from './chart-svg-title-box';
import type { ChartSvgOptions } from './chart-svg-text-metrics';
import type { Rect } from './chart-svg-util';

/** Reserve a band outside the tick labels for each non-overlay cartesian axis title. */
export function chartAxisTitlesSvg(
	model: ChartViewModel,
	area: Rect,
	frame: { width: number; height: number },
	options: ChartSvgOptions,
) {
	const plot = { ...area };
	const markup: string[] = [];
	let categoryTitleReserve = 0;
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
		const wrapLength = options.wordAxisTitleLayout
			? vertical
				? frame.height
				: frame.width
			: length;
		const box = chartTitleBox({
			title: axis.title,
			part: 'axisTitle',
			side,
			area: plot,
			frame,
			options,
			orientation: axis.title.orientation,
			layout: axis.source.title?.layout,
			wrapLength,
			outsideMargin: options.wordAxisTitleLayout && side === 'b' ? 12 : 0,
		});
		if (!box) continue;
		const { band } = box;
		markup.push(
			`<g data-chart-axis-title="${side}" transform="${box.transform}">${box.markup}</g>`,
		);
		if (axis.source.title?.overlay) continue;
		// The Word column plot adds 6 pt to the measured title box, without its minimum paint height.
		if (options.wordAxisTitleLayout && side === 'b' && axis === model.axes?.category)
			categoryTitleReserve = box.across + 8;
		if (vertical) plot.w -= band;
		else plot.h -= band;
		if (side === 'l') plot.x += band;
		if (side === 't') plot.y += band;
	}
	return { plot, markup: markup.join(''), categoryTitleReserve };
}
