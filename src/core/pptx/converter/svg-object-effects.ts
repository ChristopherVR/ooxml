// Its own module: only the exports that draw effects need it, which load it on demand.
import type { AffineMatrix } from '../../geometry/affine';
import { IDENTITY_AFFINE } from '../../geometry/affine';
import type { ShapeStyle } from '../core/types/shape-style';
import { softEdgePrimitives } from '../editor/render/effect-profile';
import {
	buildSilhouetteFilterMarkup,
	resolveGlow,
	resolveInnerShadow,
	resolveOuterShadowLayers,
	type SilhouetteEffectParams,
	type SilhouetteShadowLayer,
} from '../editor/render/silhouette-filter';
import {
	boxThrough,
	frameOnSlide,
	grown,
	isPlaced,
	onOwnAxes,
	placementMatrix,
	transformValue,
	type EffectFrame,
} from './svg-effect-frame';
import type { SvgBox } from './svg-ink-bounds';
import { svgInkBounds } from './svg-ink-bounds';
import { drawReflection, type DefineSvg } from './svg-reflection';
import { svgShadowOffset } from './svg-shadow-offset';
import type { SvgWarningKind } from './svg-unpainted';
import { svgAttributes as attrs, withSafeSvgValues } from './svg-xml';

/** What the exporter gives an effect to draw with. */
export interface EffectHost {
	/** Adds a definition; the same `key` gives the same one. */
	define: (markup: (id: string) => string, key?: string) => string;
	/**
	 * `markup` for drawing it a second time: `again` can be a reference to `once`. `undefined` when
	 * the slide has no room for that.
	 */
	twice: (markup: string) => { once: string; again: string } | undefined;
	/** The definitions of the slide, for the clip paths a drawing names. */
	definitions: readonly string[];
	/** For the PDF writer, which reads no references and rasterises what is blurred. */
	literal?: boolean;
	onUnpainted?: ((what: string, kind?: SvgWarningKind) => void) | undefined;
}

/** An outer shadow that is stretched or skewed: `matrix` maps the object onto it. */
export interface CastShadow extends SilhouetteShadowLayer {
	matrix: AffineMatrix;
}

/** The effects around an object's own paint, on the object's axes. */
export interface PaintEffects extends SilhouetteEffectParams {
	cast?: CastShadow | undefined;
	softEdge?: number | undefined;
	blur?: number | undefined;
}

/** Puts filters around a drawing; browsers and the PDF writer read different ones. */
export type EffectPainter = (
	body: string,
	size: { width: number; height: number },
	effects: PaintEffects,
	/** How far the paint reaches past the box. */
	outset: number,
	host: EffectHost,
) => string;

export interface ObjectEffectOptions {
	/** Whether the inside is painted; an inner shadow needs something to lie on. */
	filled?: boolean;
	/** The object's text, drawn over its effects and mirrored with it. */
	text?: string;
	/** The painted box on the axes of `frame`, where it is not that of the markup. */
	ink?: (frame: AffineMatrix) => SvgBox | undefined;
	/** How far the paint reaches past the frame; measured on the markup unless it is known. */
	outset?: number;
}

const NO_ROOM = 'A shadow or a reflection was left out: the slide is too large to draw in full.';
const ROTATED_REFLECTION = 'A reflection with a turn of its own is drawn without it.';

export const positive = (value: number | undefined): value is number =>
	value !== undefined && Number.isFinite(value) && value > 0;

export const hasReflection = (style: ShapeStyle) =>
	positive(style.reflectionStartOpacity) || positive(style.reflectionEndPosition);

export const isScaledShadow = (style: ShapeStyle) =>
	!style.shadows?.length &&
	isPlaced({
		scaleX: style.shadowScaleX,
		scaleY: style.shadowScaleY,
		skewX: style.shadowSkewX,
		skewY: style.shadowSkewY,
	});

export function filtered(body: string, define: DefineSvg, markup: (id: string) => string): string {
	const id = define((name) => withSafeSvgValues(markup(name)));
	return `<g${attrs({ filter: `url(#${id})` })}>${body}</g>`;
}

const paddedFilter = (
	id: string,
	size: { width: number; height: number },
	pad: number,
	content: string,
) =>
	`<filter${attrs({
		id,
		filterUnits: 'userSpaceOnUse',
		x: -pad,
		y: -pad,
		width: size.width + 2 * pad,
		height: size.height + 2 * pad,
		'color-interpolation-filters': 'sRGB',
	})}>${content}</filter>`;

export const blurred = (
	body: string,
	size: { width: number; height: number },
	radius: number,
	outset: number,
	define: DefineSvg,
) =>
	filtered(body, define, (id) =>
		paddedFilter(
			id,
			size,
			outset + 3 * radius,
			`<feGaussianBlur${attrs({ stdDeviation: radius })}/>`,
		),
	);

export const silhouette = (
	body: string,
	size: { width: number; height: number },
	params: SilhouetteEffectParams,
	outset: number,
	define: DefineSvg,
) =>
	params.shadows.length || params.glow || params.inner
		? filtered(body, define, (id) =>
				buildSilhouetteFilterMarkup(id, size.width, size.height, params, undefined, outset),
			)
		: body;

/** The stretched or skewed shadow under a drawing: its silhouette in one colour, then blurred. */
function castUnder(
	drawing: { once: string; again: string },
	{ width, height }: { width: number; height: number },
	{ matrix, blur, color, opacity }: CastShadow,
	outset: number,
	define: DefineSvg,
): string {
	const lying = boxThrough(grown({ x: 0, y: 0, width, height }, outset), matrix);
	const region = grown(lying, 1.5 * blur + 2);
	const placed = `<g${attrs({ transform: transformValue(matrix) })}>${drawing.again}</g>`;
	return filtered(
		placed,
		define,
		(id) =>
			`<filter${attrs({ id, filterUnits: 'userSpaceOnUse', ...region, 'color-interpolation-filters': 'sRGB' })}>` +
			`<feGaussianBlur${attrs({ in: 'SourceAlpha', stdDeviation: blur / 2 })}/>` +
			`<feComponentTransfer result="shape"><feFuncA${attrs({ type: 'linear', slope: opacity })}/></feComponentTransfer>` +
			`<feFlood${attrs({ 'flood-color': color })}/><feComposite in2="shape" operator="in"/></filter>`,
	);
}

/** The filters a browser runs, in the profiles the editor paints (`silhouette-filter.ts`). */
export const paintForBrowser: EffectPainter = (body, size, effects, outset, host) => {
	const { define } = host;
	const { cast, softEdge, blur } = effects;
	let own = body;
	if (positive(softEdge))
		own = filtered(own, define, (id) =>
			paddedFilter(id, size, outset, softEdgePrimitives(softEdge)),
		);
	if (positive(blur)) own = blurred(own, size, blur, outset, define);
	if (!cast) return silhouette(own, size, effects, outset, define);
	const drawing = host.twice(own);
	if (!drawing) {
		host.onUnpainted?.(NO_ROOM, 'approximated');
		return silhouette(own, size, effects, outset, define);
	}
	return (
		castUnder(drawing, size, cast, outset, define) +
		silhouette(drawing.once, size, effects, outset, define)
	);
};

/**
 * An object with the effects of `style`. A group, a table or a SmartArt drawing has them as one
 * silhouette, as in PowerPoint; so has every other object.
 */
export function drawObjectEffects(
	body: string,
	frame: EffectFrame,
	style: ShapeStyle,
	host: EffectHost,
	paint: EffectPainter,
	{ filled = false, text = '', ink, ...options }: ObjectEffectOptions = {},
): string {
	if (!body) return body + text;
	const boxOn = (axes: AffineMatrix): SvgBox =>
		(ink ?? ((own) => svgInkBounds(body, own, host.definitions)))(axes) ??
		boxThrough({ x: 0, y: 0, width: frame.width, height: frame.height }, axes);
	const axesOf = (turns: boolean | undefined) =>
		turns === false ? frameOnSlide(frame) : IDENTITY_AFFINE;

	const outset = options.outset ?? overhang(boxOn(IDENTITY_AFFINE), frame, body);
	let shadows = style.shadowOpacity === 0 ? [] : resolveOuterShadowLayers(style, undefined);
	let cast: CastShadow | undefined;
	const [layer] = shadows;
	if (style.shadows?.length) shadows = shadows.slice(0, 16);
	else if (layer && isScaledShadow(style)) {
		const axes = axesOf(style.shadowRotateWithShape);
		const matrix = placementMatrix(boxOn(axes), {
			scaleX: style.shadowScaleX,
			scaleY: style.shadowScaleY,
			skewX: style.shadowSkewX,
			skewY: style.shadowSkewY,
			alignment: style.shadowAlignment,
			dx: layer.offsetX,
			dy: layer.offsetY,
		});
		cast = { ...layer, matrix: onOwnAxes(matrix, axes) };
		shadows = [];
	} else
		shadows = shadows.map((shadow) => {
			const { dx, dy } = svgShadowOffset(
				frame,
				shadow.offsetX,
				shadow.offsetY,
				style.shadowRotateWithShape,
			);
			return { ...shadow, offsetX: dx, offsetY: dy };
		});

	// A colour without an alpha is opaque, as PowerPoint draws it.
	const glow = resolveGlow({ ...style, glowOpacity: style.glowOpacity ?? 1 });
	let inner =
		filled && style.innerShadowOpacity !== 0
			? resolveInnerShadow({ ...style, innerShadowOpacity: style.innerShadowOpacity ?? 1 })
			: undefined;
	if (inner) {
		const { dx, dy } = svgShadowOffset(
			frame,
			inner.offsetX,
			inner.offsetY,
			style.innerShadowRotateWithShape,
		);
		inner = { ...inner, offsetX: dx, offsetY: dy };
	}
	const drawn =
		paint(
			body,
			frame,
			{
				shadows,
				cast,
				softEdge: style.softEdgeRadius,
				blur: style.blurRadius,
				...(glow && { glow }),
				...(inner && { inner }),
			},
			outset,
			host,
		) + text;
	if (!hasReflection(style)) return drawn;

	if (style.reflectionRotation) host.onUnpainted?.(ROTATED_REFLECTION, 'approximated');
	const drawing = host.twice(drawn);
	if (!drawing) {
		host.onUnpainted?.(NO_ROOM, 'approximated');
		return drawn;
	}
	const axes = axesOf(style.reflectionRotateWithShape);
	// The usual half a point of blur would only make a coarse picture of a sharp copy in a PDF.
	const blur = host.literal && (style.reflectionBlurRadius ?? 0) < 1.5 ? 0 : undefined;
	const reflection = blur === undefined ? style : { ...style, reflectionBlurRadius: blur };
	return (
		drawReflection(
			drawing.again,
			boxOn(axes),
			reflection,
			outset + reachOf(frame, style, cast),
			host.define,
			axes,
		) + drawing.once
	);
}

/** The room that effects inside a group are given around what they surround. */
const INNER_EFFECTS = 100;

/** How far an object's paint reaches past its frame; the frame of a group is only what its file says. */
const overhang = ({ x, y, width, height }: SvgBox, frame: EffectFrame, body: string) =>
	Math.max(0, -x, -y, x + width - frame.width, y + height - frame.height) +
	(body.includes(' filter="') ? INNER_EFFECTS : 2);

/** How far the shadow and the glow that are mirrored with an object lie outside it. */
function reachOf(
	{ width, height }: EffectFrame,
	style: ShapeStyle,
	cast: CastShadow | undefined,
): number {
	const blur = style.shadowColor ? (style.shadowBlur ?? 0) : 0;
	const glow = style.glowColor ? (style.glowRadius ?? 0) : 0;
	let shadow = Math.hypot(style.shadowOffsetX ?? 0, style.shadowOffsetY ?? 0);
	if (cast) {
		const lying = boxThrough({ x: 0, y: 0, width, height }, cast.matrix);
		shadow = Math.max(
			-lying.x,
			-lying.y,
			lying.x + lying.width - width,
			lying.y + lying.height - height,
		);
	}
	const reach = Math.max(0, style.shadowColor ? shadow + blur : 0, glow);
	return Number.isFinite(reach) ? reach : 0;
}
