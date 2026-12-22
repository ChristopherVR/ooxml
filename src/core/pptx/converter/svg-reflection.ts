// Its own module: only the deck export needs it, which is loaded on demand.
import type { ShapeStyle } from '../core/types/shape-style';
import { svgAttributes as attrs } from './svg-xml';

/** Adds a definition to the slide and returns its id. */
export type DefineSvg = (markup: (id: string) => string) => string;

export type SvgReflection = Pick<
	ShapeStyle,
	| 'reflectionStartOpacity'
	| 'reflectionEndOpacity'
	| 'reflectionStartPosition'
	| 'reflectionEndPosition'
	| 'reflectionBlurRadius'
	| 'reflectionDistance'
	| 'reflectionDirection'
	| 'reflectionFadeDirection'
	| 'reflectionScaleX'
	| 'reflectionScaleY'
	| 'reflectionSkewX'
	| 'reflectionSkewY'
	| 'reflectionRotation'
	| 'reflectionAlignment'
>;

const share = (value: number | undefined, fallback: number) =>
	value !== undefined && Number.isFinite(value) ? Math.min(1, Math.max(0, value)) : fallback;
const length = (value: number | undefined) =>
	value !== undefined && Number.isFinite(value) ? Math.max(0, value) : 0;

/** The mirrored, fading copy of `body` (`a:reflection`, ECMA-376 20.1.8.50). */
export function drawReflection(
	body: string,
	box: { x: number; y: number; width: number; height: number },
	reflection: SvgReflection,
	/** How far the paint reaches past the box. */
	outset: number,
	define: DefineSvg,
): string | undefined {
	const scale = -(reflection.reflectionScaleY ?? -100_000) / 100_000;
	const upright =
		(reflection.reflectionScaleX ?? 100_000) === 100_000 &&
		!reflection.reflectionSkewX &&
		!reflection.reflectionSkewY &&
		!reflection.reflectionRotation &&
		(reflection.reflectionFadeDirection ?? 90) === 90;
	if (!upright || !(scale > 0 && Number.isFinite(scale)) || !(box.height > 0)) return undefined;
	const align = reflection.reflectionAlignment ?? 'b';
	const anchor = box.y + (align.startsWith('b') ? 1 : align.startsWith('t') ? 0 : 0.5) * box.height;
	const distance = length(reflection.reflectionDistance);
	const direction = ((reflection.reflectionDirection ?? 90) * Math.PI) / 180;
	const dx = +(Math.cos(direction) * distance).toFixed(3);
	const dy = +(Math.sin(direction) * distance).toFixed(3);
	const bottom = anchor + (anchor - box.y) * scale + dy;
	const top = bottom - box.height * scale;
	const blur = length(reflection.reflectionBlurRadius) / 2;
	const pad = outset + blur * 3 + 2;
	const region = {
		x: box.x - pad + dx,
		y: top - pad,
		width: box.width + 2 * pad,
		height: bottom - top + 2 * pad,
	};
	const start = share(reflection.reflectionStartPosition, 0);
	const fade = define(
		(id) =>
			`<linearGradient${attrs({ id, gradientUnits: 'userSpaceOnUse', x1: 0, y1: top, x2: 0, y2: bottom })}>` +
			`<stop${attrs({ offset: start, 'stop-color': '#fff', 'stop-opacity': share(reflection.reflectionStartOpacity, 1) })}/>` +
			`<stop${attrs({ offset: Math.max(start, share(reflection.reflectionEndPosition, 1)), 'stop-color': '#fff', 'stop-opacity': share(reflection.reflectionEndOpacity, 0) })}/>` +
			'</linearGradient>',
	);
	const mask = define(
		(id) =>
			`<mask${attrs({ id, maskUnits: 'userSpaceOnUse', ...region })}><rect${attrs({ ...region, fill: `url(#${fade})` })}/></mask>`,
	);
	const filter =
		blur > 0
			? define(
					(id) =>
						`<filter${attrs({
							id,
							filterUnits: 'userSpaceOnUse',
							x: box.x - pad,
							y: box.y - pad,
							width: box.width + 2 * pad,
							height: box.height + 2 * pad,
						})}><feGaussianBlur${attrs({ stdDeviation: blur })}/></filter>`,
				)
			: undefined;
	const mirrored = attrs({
		transform: `translate(${dx} ${bottom + box.y * scale}) scale(1 ${-scale})`,
		filter: filter && `url(#${filter})`,
	});
	return `<g${attrs({ mask: `url(#${mask})` })}><g${mirrored}>${body}</g></g>`;
}
