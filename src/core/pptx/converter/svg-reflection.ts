// Its own module: only the exports that draw effects need it, which load it on demand.
import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../../geometry/affine';
import { invertAffine } from '../../geometry/affine-point';
import type { ShapeStyle } from '../core/types/shape-style';
import { boxThrough, grown, placementMatrix, transformValue } from './svg-effect-frame';
import type { SvgBox } from './svg-ink-bounds';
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
	| 'reflectionAlignment'
>;

const share = (value: number | undefined, fallback: number) =>
	value !== undefined && Number.isFinite(value) ? Math.min(1, Math.max(0, value)) : fallback;
const length = (value: number | undefined) =>
	value !== undefined && Number.isFinite(value) ? Math.max(0, value) : 0;
const radians = (degrees: number | undefined) =>
	((degrees !== undefined && Number.isFinite(degrees) ? degrees : 90) * Math.PI) / 180;

/**
 * The mirrored, fading copy of an object (`a:reflection`, ECMA-376 20.1.8.50).
 *
 * `copy` is the drawing on the object's own axes. `box` is what it paints, on the axes the
 * reflection keeps to: the object's own, or with `frame` the slide's, for a reflection that does
 * not turn with its object. The opacities change along the fade direction from one corner of the
 * reflection's box to the other, as measured in PowerPoint.
 */
export function drawReflection(
	copy: string,
	box: SvgBox,
	reflection: SvgReflection,
	/** How far the paint reaches past the box. */
	outset: number,
	define: DefineSvg,
	frame: AffineMatrix = IDENTITY_AFFINE,
): string {
	const direction = radians(reflection.reflectionDirection);
	const distance = length(reflection.reflectionDistance);
	const matrix = placementMatrix(box, {
		scaleX: reflection.reflectionScaleX,
		// Without `sy` PowerPoint keeps the default of the format, 100 %: a copy that is not mirrored.
		scaleY: reflection.reflectionScaleY,
		skewX: reflection.reflectionSkewX,
		skewY: reflection.reflectionSkewY,
		alignment: reflection.reflectionAlignment,
		dx: +(Math.cos(direction) * distance).toFixed(3),
		dy: +(Math.sin(direction) * distance).toFixed(3),
	});
	const mirrored = boxThrough(box, matrix);
	const blur = length(reflection.reflectionBlurRadius) / 2;
	const stretch = Math.max(1, ...matrix.slice(0, 4).map(Math.abs));
	const region = grown(mirrored, (outset + 2) * stretch + blur * 3);
	const fadeAngle = radians(reflection.reflectionFadeDirection);
	const [cos, sin] = [Math.cos(fadeAngle), Math.sin(fadeAngle)].map((part) => +part.toFixed(6));
	const reach = (Math.abs(cos!) * mirrored.width + Math.abs(sin!) * mirrored.height) / 2;
	const [cx, cy] = [mirrored.x + mirrored.width / 2, mirrored.y + mirrored.height / 2];
	const start = share(reflection.reflectionStartPosition, 0);
	const end = Math.max(start, share(reflection.reflectionEndPosition, 1));
	const opaque = share(reflection.reflectionStartOpacity, 1);
	const faint = share(reflection.reflectionEndOpacity, 0);
	const fade = define(
		(id) =>
			`<linearGradient${attrs({
				id,
				gradientUnits: 'userSpaceOnUse',
				x1: cx - cos! * reach,
				y1: cy - sin! * reach,
				x2: cx + cos! * reach,
				y2: cy + sin! * reach,
			})}>` +
			// A stop at each end as well: the PDF writer stretches the stops it has over the whole line.
			[
				...(start > 0 ? [[0, opaque]] : []),
				[start, opaque],
				[end, faint],
				...(end < 1 ? [[1, faint]] : []),
			]
				.map(
					([offset, opacity]) =>
						`<stop${attrs({ offset, 'stop-color': '#fff', 'stop-opacity': opacity })}/>`,
				)
				.join('') +
			'</linearGradient>',
	);
	const mask = define(
		(id) =>
			`<mask${attrs({ id, maskUnits: 'userSpaceOnUse', ...region })}><rect${attrs({ ...region, fill: `url(#${fade})` })}/></mask>`,
	);
	let drawn = `<g${attrs({ transform: transformValue(composeAffine(matrix, frame)) })}>${copy}</g>`;
	if (blur > 0) {
		const filter = define(
			(id) =>
				`<filter${attrs({ id, filterUnits: 'userSpaceOnUse', ...region })}><feGaussianBlur${attrs({ stdDeviation: blur })}/></filter>`,
		);
		drawn = `<g${attrs({ filter: `url(#${filter})` })}>${drawn}</g>`;
	}
	const faded = `<g data-reflection=""${attrs({ mask: `url(#${mask})` })}>${drawn}</g>`;
	const upright = transformValue(invertAffine(frame) ?? IDENTITY_AFFINE);
	return upright ? `<g${attrs({ transform: upright })}>${faded}</g>` : faded;
}
