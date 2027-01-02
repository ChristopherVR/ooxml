/**
 * The outer shadow, glow and inner shadow of a painted silhouette as one SVG `<filter>`, shared by
 * the editor's renderers (`silhouette-effects` in `ooxml-ui/pptx`) and the SVG export.
 *
 * @module render/silhouette-filter
 */
import type { ShapeStyle } from '../../core/types/shape-style';
import { escapeSvgXml } from '../../converter/svg-xml';
import { glowCssLengths, shadowBlurToCss } from './effect-profile';

/** One outer shadow layer, in the units of the box-shadow it replaces. */
export interface SilhouetteShadowLayer {
	readonly offsetX: number;
	readonly offsetY: number;
	/** The CSS blur length (twice the Gaussian's deviation). */
	readonly blur: number;
	/** `#RRGGBB`. */
	readonly color: string;
	readonly opacity: number;
}

/** A glow: the silhouette grown by `spread` then blurred by `blur` (a CSS length). */
export interface SilhouetteGlow {
	readonly spread: number;
	readonly blur: number;
	readonly color: string;
	readonly opacity: number;
}

/** An inner shadow: the offset points to the edge it hugs (as in PowerPoint). */
export interface SilhouetteInnerShadow {
	readonly offsetX: number;
	readonly offsetY: number;
	/** The CSS blur length (twice the Gaussian's deviation). */
	readonly blur: number;
	readonly color: string;
	readonly opacity: number;
}

/** The effects a silhouette filter paints. */
export interface SilhouetteEffectParams {
	readonly shadows: readonly SilhouetteShadowLayer[];
	readonly glow?: SilhouetteGlow;
	readonly inner?: SilhouetteInnerShadow;
}

const DEFAULT_SHADOW = '#000000';
const DEFAULT_GLOW = '#ffff00';

/** Offsets on the outer ring of the glow dilation, and on the inner ring. */
const GLOW_RING_STEPS = 24;
const GLOW_INNER_RING_STEPS = 12;

function unit(value: number): number {
	return Math.min(1, Math.max(0, value));
}

/** A six-digit colour as CSS, or `fallback`. */
export function silhouetteColor(value: string | undefined, fallback: string): string {
	if (!value || value === 'transparent') {
		return fallback;
	}
	const candidate = value.startsWith('#') ? value : `#${value}`;
	return /^#[0-9A-Fa-f]{6}$/u.test(candidate) ? candidate : fallback;
}

function finite(value: number | undefined): value is number {
	return typeof value === 'number' && Number.isFinite(value);
}

/**
 * The outer shadow layers of a style, exactly as the `box-shadow` path resolves
 * them (`getOuterShadowCss` / `getMultiLayerShadowCss`).
 */
export function resolveOuterShadowLayers(
	style: ShapeStyle,
	rotation: number | undefined,
): SilhouetteShadowLayer[] {
	const layers: SilhouetteShadowLayer[] = [];
	if (style.shadows && style.shadows.length > 0) {
		for (const shadow of style.shadows) {
			if (!shadow.color || shadow.color === 'transparent') {
				continue;
			}
			const angle = ((shadow.angle ?? 0) * Math.PI) / 180;
			const distance = shadow.distance ?? 0;
			layers.push({
				offsetX: Math.cos(angle) * distance,
				offsetY: Math.sin(angle) * distance,
				blur: Math.max(0, shadow.blur ?? 6),
				color: silhouetteColor(shadow.color, DEFAULT_SHADOW),
				opacity: unit(shadow.opacity ?? 0.35),
			});
		}
		return layers;
	}
	if (!style.shadowColor || style.shadowColor === 'transparent') {
		return layers;
	}
	const ooxml = style.outerShadowXml !== undefined;
	let offsetX: number;
	let offsetY: number;
	if (finite(style.shadowAngle) && finite(style.shadowDistance)) {
		const angle =
			style.shadowRotateWithShape === false && typeof rotation === 'number'
				? style.shadowAngle - rotation
				: style.shadowAngle;
		offsetX = Math.cos((angle * Math.PI) / 180) * style.shadowDistance;
		offsetY = Math.sin((angle * Math.PI) / 180) * style.shadowDistance;
	} else {
		offsetX = finite(style.shadowOffsetX) ? style.shadowOffsetX : ooxml ? 0 : 4;
		offsetY = finite(style.shadowOffsetY) ? style.shadowOffsetY : ooxml ? 0 : 4;
	}
	const rawBlur = finite(style.shadowBlur) ? Math.max(0, style.shadowBlur) : ooxml ? 0 : 6;
	layers.push({
		offsetX,
		offsetY,
		blur: ooxml ? shadowBlurToCss(rawBlur) : rawBlur,
		color: silhouetteColor(style.shadowColor, DEFAULT_SHADOW),
		opacity: finite(style.shadowOpacity) ? unit(style.shadowOpacity) : ooxml ? 1 : 0.35,
	});
	return layers;
}

/** The glow of a style as dilation and blur lengths, or `undefined`. */
export function resolveGlow(style: ShapeStyle): SilhouetteGlow | undefined {
	if (!style.glowColor || style.glowColor === 'transparent' || !style.glowRadius) {
		return undefined;
	}
	if (!(style.glowRadius > 0)) {
		return undefined;
	}
	const { spread, blur } = glowCssLengths(style.glowRadius);
	return {
		spread,
		blur,
		color: silhouetteColor(style.glowColor, DEFAULT_GLOW),
		opacity: finite(style.glowOpacity) ? unit(style.glowOpacity) : 0.75,
	};
}

/** The inner shadow of a style, with the numbers `getInnerShadowCss` uses. */
export function resolveInnerShadow(style: ShapeStyle): SilhouetteInnerShadow | undefined {
	if (!style.innerShadowColor || style.innerShadowColor === 'transparent') {
		return undefined;
	}
	return {
		offsetX: finite(style.innerShadowOffsetX) ? style.innerShadowOffsetX : 0,
		offsetY: finite(style.innerShadowOffsetY) ? style.innerShadowOffsetY : 0,
		blur: shadowBlurToCss(finite(style.innerShadowBlur) ? Math.max(0, style.innerShadowBlur) : 6),
		color: silhouetteColor(style.innerShadowColor, DEFAULT_SHADOW),
		opacity: finite(style.innerShadowOpacity) ? unit(style.innerShadowOpacity) : 0.5,
	};
}

function px(value: number): string {
	return String(Math.round(value * 100) / 100);
}

/**
 * A layer's opacity as an alpha scale on its mask, rather than `flood-opacity`.
 * Several copies of a shape's `<filter>` share one id (the editor canvas, a
 * thumbnail, the stage), and `url(#id)` resolves to the FIRST in the document.
 * When that one sits in a `display:none` subtree (the editable canvas under a
 * running show), CSS properties such as `flood-opacity` are never resolved, so
 * the layer painted at the default opacity 1: a presentation of the Vue and
 * vanilla bindings drew every shadow 1.4x too dark, unlike the other three.
 * `feFuncA@slope` is a plain attribute and reads the same everywhere.
 */
function scaledAlpha(input: string, result: string, opacity: number): string {
	return `<feComponentTransfer in="${input}" result="${result}"><feFuncA type="linear" slope="${px(opacity)}"/></feComponentTransfer>`;
}

/** Which end of a morph a layer belongs to; its opacity follows `--pptx-morph-p`. */
export type SilhouetteMorphSide = 'out' | 'in';

/** The custom property carrying a morph's eased progress (see `silhouette-morph`). */
export const MORPH_PROGRESS_VAR = '--pptx-morph-p';

/**
 * The flood of one layer. A static layer scales its mask by an attribute (see
 * `scaledAlpha`); a morph layer takes `flood-opacity` from the morph's progress
 * custom property, which the container's keyframes animate: `1 - p` for the
 * outgoing end, `p` for the incoming one (PowerPoint dissolves both ends'
 * effects). Every copy of the filter has an id of its own (`svg-id-scope`), so
 * the CSS-driven value resolves in the copy that paints it.
 */
function flood(color: string, result: string, opacity: number, side?: SilhouetteMorphSide): string {
	if (!side) {
		return `<feFlood flood-color="${color}" result="${result}"/>`;
	}
	const k =
		side === 'out' ? `(1 - var(${MORPH_PROGRESS_VAR}, 1))` : `var(${MORPH_PROGRESS_VAR}, 1)`;
	return `<feFlood flood-color="${color}" flood-opacity="${side === 'out' ? 0 : px(opacity)}" style="flood-opacity:calc(${px(opacity)} * ${k})" result="${result}"/>`;
}

/** The layer opacity step: a static alpha scale, or none for a morph layer. */
function alpha(
	input: string,
	result: string,
	opacity: number,
	side?: SilhouetteMorphSide,
): { markup: string; mask: string } {
	return side
		? { markup: '', mask: input }
		: { markup: scaledAlpha(input, result, opacity), mask: result };
}

/** The image `input` grown by `radius` (two rings of offset copies), as the primitive `result`. */
export function grownSilhouetteMarkup(
	input: string,
	radius: number,
	tag: string,
	result: string,
): string {
	const parts: string[] = [];
	const names: string[] = [];
	const ring = (reach: number, steps: number, ringTag: string): void => {
		for (let i = 0; i < steps; i++) {
			const angle = (2 * Math.PI * i) / steps;
			const name = `${tag}${ringTag}${i}`;
			names.push(name);
			parts.push(
				`<feOffset in="${escapeSvgXml(input)}" dx="${px(Math.cos(angle) * reach)}" dy="${px(Math.sin(angle) * reach)}" result="${name}"/>`,
			);
		}
	};
	if (radius > 0.01) {
		ring(radius, GLOW_RING_STEPS, 'gr');
		ring(radius / 2, GLOW_INNER_RING_STEPS, 'gi');
	}
	const merge = [...names, input].map((name) => `<feMergeNode in="${name}"/>`);
	parts.push(`<feMerge result="${escapeSvgXml(result)}">${merge.join('')}</feMerge>`);
	return parts.join('');
}

function glowMarkup(glow: SilhouetteGlow, tag: string, side?: SilhouetteMorphSide): string {
	const parts = [grownSilhouetteMarkup('SourceAlpha', glow.spread, tag, `${tag}glowGrown`)];
	parts.push(
		`<feGaussianBlur in="${tag}glowGrown" stdDeviation="${px(glow.blur / 2)}" result="${tag}glowBlur"/>`,
	);
	const scaled = alpha(`${tag}glowBlur`, `${tag}glowMask`, glow.opacity, side);
	parts.push(
		scaled.markup,
		flood(glow.color, `${tag}glowColor`, glow.opacity, side),
		`<feComposite in="${tag}glowColor" in2="${scaled.mask}" operator="in" result="${tag}glowLayer"/>`,
	);
	return parts.join('');
}

/** How far the layers of `params` reach past the box. */
function effectReach(params: SilhouetteEffectParams): number {
	let reach = 0;
	for (const s of params.shadows) {
		reach = Math.max(reach, Math.hypot(s.offsetX, s.offsetY) + 1.5 * s.blur);
	}
	if (params.glow) {
		reach = Math.max(reach, params.glow.spread + 1.5 * params.glow.blur);
	}
	if (params.inner) {
		reach = Math.max(
			reach,
			Math.hypot(params.inner.offsetX, params.inner.offsetY) + 1.5 * params.inner.blur,
		);
	}
	return reach;
}

/** The painted layers of one end's effects, and the names to stack. */
interface EffectLayers {
	readonly parts: string[];
	readonly glow: string[];
	readonly shadows: string[];
	readonly inner: string[];
}

function effectLayers(
	params: SilhouetteEffectParams,
	tag: string,
	side?: SilhouetteMorphSide,
): EffectLayers {
	const out: EffectLayers = { parts: [], glow: [], shadows: [], inner: [] };
	if (params.glow) {
		out.parts.push(glowMarkup(params.glow, tag, side));
		out.glow.push(`${tag}glowLayer`);
	}
	params.shadows.forEach((s, i) => {
		const name = `${tag}shadow${i}`;
		const scaled = alpha(`${name}Off`, `${name}Mask`, s.opacity, side);
		out.parts.push(
			`<feGaussianBlur in="SourceAlpha" stdDeviation="${px(s.blur / 2)}" result="${name}Blur"/>`,
			`<feOffset in="${name}Blur" dx="${px(s.offsetX)}" dy="${px(s.offsetY)}" result="${name}Off"/>`,
			scaled.markup,
			flood(s.color, `${name}Color`, s.opacity, side),
			`<feComposite in="${name}Color" in2="${scaled.mask}" operator="in" result="${name}"/>`,
		);
		out.shadows.push(name);
	});
	if (params.inner) {
		const i = params.inner;
		const name = `${tag}inner`;
		const scaled = alpha(`${name}Blur`, `${name}Mask`, i.opacity, side);
		out.parts.push(
			`<feComponentTransfer in="SourceAlpha" result="${name}Inv"><feFuncA type="table" tableValues="1 0"/></feComponentTransfer>`,
			`<feOffset in="${name}Inv" dx="${px(-i.offsetX)}" dy="${px(-i.offsetY)}" result="${name}Off"/>`,
			`<feGaussianBlur in="${name}Off" stdDeviation="${px(i.blur / 2)}" result="${name}Blur"/>`,
			scaled.markup,
			flood(i.color, `${name}Flood`, i.opacity, side),
			`<feComposite in="${name}Flood" in2="${scaled.mask}" operator="in" result="${name}Color"/>`,
			`<feComposite in="${name}Color" in2="SourceAlpha" operator="in" result="${name}Layer"/>`,
		);
		out.inner.push(`${name}Layer`);
	}
	return out;
}

/** Pairs the layers of the two ends by position, summed: a dissolve never dips. */
function pairLayers(a: string[], b: string[], tag: string, parts: string[]): string[] {
	const names: string[] = [];
	for (let i = 0; i < Math.max(a.length, b.length); i++) {
		const x = a[i];
		const y = b[i];
		if (x && y) {
			parts.push(
				`<feComposite in="${x}" in2="${y}" operator="arithmetic" k1="0" k2="1" k3="1" k4="0" result="${tag}${i}"/>`,
			);
			names.push(`${tag}${i}`);
		} else {
			names.push((x ?? y) as string);
		}
	}
	return names;
}

/**
 * The `<filter>` markup that paints `params` around an element of `width` x
 * `height`. With `outgoing`, the effects of the other end of a morph are
 * painted too, dissolving out as `params` dissolve in (see `silhouette-morph`).
 */
export function buildSilhouetteFilterMarkup(
	filterId: string,
	width: number,
	height: number,
	params: SilhouetteEffectParams,
	outgoing?: SilhouetteEffectParams,
	/** How far the paint itself reaches past the box (line ends, wide outlines). */
	outset = 0,
): string {
	const pad =
		Math.ceil(Math.max(effectReach(params), outgoing ? effectReach(outgoing) : 0)) +
		4 +
		Math.ceil(outset);
	const parts: string[] = [
		`<filter id="${escapeSvgXml(filterId)}" filterUnits="userSpaceOnUse" x="${-pad}" y="${-pad}" width="${px(Math.max(width, 1) + 2 * pad)}" height="${px(Math.max(height, 1) + 2 * pad)}" color-interpolation-filters="sRGB">`,
	];
	const into = effectLayers(params, '', outgoing ? 'in' : undefined);
	parts.push(...into.parts);
	let { glow, shadows, inner } = into;
	if (outgoing) {
		const out = effectLayers(outgoing, 'o', 'out');
		parts.push(...out.parts);
		glow = pairLayers(out.glow, into.glow, 'sumglow', parts);
		shadows = pairLayers(out.shadows, into.shadows, 'sumshadow', parts);
		inner = pairLayers(out.inner, into.inner, 'suminner', parts);
	}
	// Bottom to top: the glow, the shadows (the last one lowest, like a box-shadow
	// list), then the shape itself and the inner shadow.
	const stack = [...glow, ...[...shadows].reverse()];
	parts.push(
		`<feMerge>${[...stack, 'SourceGraphic', ...inner].map((n) => `<feMergeNode in="${n}"/>`).join('')}</feMerge>`,
		'</filter>',
	);
	return parts.join('');
}
