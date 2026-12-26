// Its own module: only the exports that draw effects need it, which load it on demand.
import { EMU_PER_PIXEL, EMU_PER_POINT } from '../../units/constants';
import type { ChartPptxElement } from '../core/types/elements';
import type { ShapeStyle } from '../core/types/shape-style';
import { drawObjectEffects, type EffectHost, type EffectPainter } from './svg-object-effects';
import { svgAttributes as attrs } from './svg-xml';

/** The corners of a chart, as measured in PowerPoint; a file without `c:roundedCorners` has them. */
const CHART_CORNER = (10 * EMU_PER_POINT) / EMU_PER_PIXEL;

const AREA = /<rect [^<>]*data-chart-part="chartArea"\/>/u;
const paintOf = (area: string, name: string) =>
	new RegExp(` ${name}="([^"]*)"`, 'u').exec(area)?.[1] ?? 'none';

/**
 * A chart with the effects of its area. PowerPoint draws a shadow of the frame even when the area
 * is not filled, and only outside it; the glow of a chart without a fill follows its border; soft
 * edges fade the fill and leave the border and the plot alone.
 */
export function drawChartEffects(
	markup: string,
	el: ChartPptxElement,
	style: ShapeStyle,
	host: EffectHost,
	paint: EffectPainter,
): string {
	const { width, height } = el;
	const area = AREA.exec(markup)?.[0] ?? '';
	const [fill, stroke] = [paintOf(area, 'fill'), paintOf(area, 'stroke')];
	const radius =
		el.chartData?.roundedCorners === false
			? undefined
			: Math.min(CHART_CORNER, width / 2, height / 2);
	const size = { width, height, rx: radius };
	const chart = area
		? markup.replace(area, () => area.replace(/\/>$/u, `${attrs({ rx: radius })}/>`))
		: markup;
	const around = (own: ShapeStyle, body = `<rect${attrs({ ...size, fill: '#000' })}/>`) =>
		drawObjectEffects(body, el, own, host, paint);
	if (style.softEdgeRadius && fill !== 'none') {
		// The area is drawn here instead, under the chart, whose own viewport would cut the shadow.
		const filled = around(style, `<rect${attrs({ ...size, fill })}/>`);
		const border = `<rect${attrs({ ...size, fill: 'none', stroke, 'stroke-width': paintOf(area, 'stroke-width') })}/>`;
		return `${filled}${stroke === 'none' ? '' : border}${markup.replace(area, '')}`;
	}
	const { glowColor, ...shadow } = style;
	const hollow = fill === 'none';
	const under =
		style.shadowColor || !hollow
			? cutOut(around({ ...(hollow ? shadow : style), softEdgeRadius: 0 }), size, host)
			: '';
	const halo =
		hollow && glowColor && stroke !== 'none'
			? around(
					{ glowColor, glowRadius: style.glowRadius, glowOpacity: style.glowOpacity },
					`<rect${attrs({ ...size, fill: 'none', stroke, 'stroke-width': paintOf(area, 'stroke-width') })}/>`,
				)
			: '';
	return under + halo + chart;
}

/** `markup` outside the frame only. */
function cutOut(
	markup: string,
	{ width: w, height: h, rx: r = 0 }: { width: number; height: number; rx: number | undefined },
	host: EffectHost,
): string {
	const far = 20 * (w + h) + 1000;
	const arc = (x: number, y: number) => (r ? `A${r} ${r} 0 0 1 ${x} ${y}` : '');
	const frame = `M${r} 0H${w - r}${arc(w, r)}V${h - r}${arc(w - r, h)}H${r}${arc(0, h - r)}V${r}${arc(r, 0)}Z`;
	const clip = host.define(
		(id) =>
			`<clipPath${attrs({ id })}><path${attrs({ d: `M${-far} ${-far}H${far}V${far}H${-far}Z${frame}`, 'clip-rule': 'evenodd' })}/></clipPath>`,
	);
	return `<g${attrs({ 'clip-path': `url(#${clip})` })}>${markup}</g>`;
}
