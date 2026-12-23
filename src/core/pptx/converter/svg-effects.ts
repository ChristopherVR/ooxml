// Its own module: only the deck export needs it, which is loaded on demand.
import type { PptxElementWithShapeStyle } from '../core/types/elements';
import type { ShapeStyle } from '../core/types/shape-style';
import type { TextSegment, TextStyle } from '../core/types/text';
import { textBodyTurnDegrees } from '../core/utils/text-body-rotation';
import { bulletMarkerFontSize } from '../editor/render/bullet-marker-size';
import {
	glowCssLengths,
	softEdgePrimitives,
	TEXT_SHADOW_BLUR_TO_CSS,
} from '../editor/render/effect-profile';
import {
	buildSilhouetteFilterMarkup,
	resolveGlow,
	resolveInnerShadow,
	resolveOuterShadowLayers,
	silhouetteColor,
	type SilhouetteEffectParams,
} from '../editor/render/silhouette-filter';
import { drawCompoundLine } from './svg-compound-line';
import { drawReflection, type DefineSvg, type SvgReflection } from './svg-reflection';
import { svgShadowOffset } from './svg-shadow-offset';
import type { SvgTextSegment } from './svg-text-runs';
import type { SvgWarningKind } from './svg-unpainted';
import { svgAttributes as attrs, withSafeSvgValues } from './svg-xml';

interface EffectHost {
	/** Adds a definition; the same `key` gives the same one. */
	define: (markup: (id: string) => string, key?: string) => string;
	onUnpainted?: ((what: string, kind?: SvgWarningKind) => void) | undefined;
}

const SCALED_SHADOW = 'Scaled and skewed shadows are not drawn.';
const TURNED_REFLECTION = 'A reflection that is turned, stretched sideways or skewed was left out.';

const positive = (value: number | undefined): value is number =>
	value !== undefined && Number.isFinite(value) && value > 0;

function filtered(body: string, define: DefineSvg, markup: (id: string) => string): string {
	const id = define((name) => withSafeSvgValues(markup(name)));
	return `<g${attrs({ filter: `url(#${id})` })}>${body}</g>`;
}

const paddedFilter = (
	id: string,
	box: { width: number; height: number },
	pad: number,
	content: string,
) =>
	`<filter${attrs({
		id,
		filterUnits: 'userSpaceOnUse',
		x: -pad,
		y: -pad,
		width: box.width + 2 * pad,
		height: box.height + 2 * pad,
		'color-interpolation-filters': 'sRGB',
	})}>${content}</filter>`;

const blurred = (
	body: string,
	box: { width: number; height: number },
	radius: number,
	outset: number,
	define: DefineSvg,
) =>
	filtered(body, define, (id) =>
		paddedFilter(
			id,
			box,
			outset + 3 * radius,
			`<feGaussianBlur${attrs({ stdDeviation: radius })}/>`,
		),
	);

const silhouette = (
	body: string,
	box: { width: number; height: number },
	params: SilhouetteEffectParams,
	outset: number,
	define: DefineSvg,
) =>
	params.shadows.length || params.glow || params.inner
		? filtered(body, define, (id) =>
				buildSilhouetteFilterMarkup(id, box.width, box.height, params, undefined, outset),
			)
		: body;

function shapeShadows(
	el: PptxElementWithShapeStyle,
	style: ShapeStyle,
	host: EffectHost,
): SilhouetteEffectParams['shadows'] {
	if (style.shadows?.length) return resolveOuterShadowLayers(style, undefined).slice(0, 16);
	if (!style.shadowColor || style.shadowOpacity === 0) return [];
	if (
		(style.shadowScaleX ?? 100000) !== 100000 ||
		(style.shadowScaleY ?? 100000) !== 100000 ||
		style.shadowSkewX ||
		style.shadowSkewY
	) {
		host.onUnpainted?.(SCALED_SHADOW, 'approximated');
		return [];
	}
	return resolveOuterShadowLayers(style, undefined).map((layer) => {
		const { dx, dy } = svgShadowOffset(
			el,
			layer.offsetX,
			layer.offsetY,
			style.shadowRotateWithShape,
		);
		return { ...layer, offsetX: dx, offsetY: dy };
	});
}

/**
 * The effects of a shape, a picture or a line around `body`, in the profiles the editor paints
 * (`silhouette-filter.ts`, `effect-profile.ts`).
 */
function drawShapeEffects(
	body: string,
	el: PptxElementWithShapeStyle,
	/** Whether the inside is painted; an inner shadow needs something to lie on. */
	filled: boolean,
	host: EffectHost,
): string {
	const style = el.shapeStyle;
	if (!style || !body) return body;
	const { define } = host;
	// Arrow heads and mitred corners reach past the box, and so do the ends of a turned text.
	const outset =
		5 * Math.max(0, style.strokeWidth ?? 1) +
		(textBodyTurnDegrees(el) ? Math.hypot(el.width, el.height) / 2 : 0);
	let own = body;
	const { softEdgeRadius, blurRadius } = style;
	if (positive(softEdgeRadius))
		own = filtered(own, define, (id) =>
			paddedFilter(id, el, outset, softEdgePrimitives(softEdgeRadius)),
		);
	if (positive(blurRadius)) own = blurred(own, el, blurRadius, outset, define);
	const glow = resolveGlow(style);
	let inner = filled && style.innerShadowOpacity !== 0 ? resolveInnerShadow(style) : undefined;
	if (inner) {
		const { dx, dy } = svgShadowOffset(
			el,
			inner.offsetX,
			inner.offsetY,
			style.innerShadowRotateWithShape,
		);
		inner = { ...inner, offsetX: dx, offsetY: dy };
	}
	const drawn = silhouette(
		own,
		el,
		{ shadows: shapeShadows(el, style, host), ...(glow && { glow }), ...(inner && { inner }) },
		outset,
		define,
	);
	if (!positive(style.reflectionStartOpacity) && !positive(style.reflectionEndPosition))
		return drawn;
	// Without `rotWithShape` a reflection falls down the slide however the shape is turned.
	const turned =
		style.reflectionRotateWithShape === false && Boolean(el.rotation || el.flipVertical);
	const mirrored = turned
		? undefined
		: drawReflection(
				own,
				{ x: 0, y: 0, width: el.width, height: el.height },
				style,
				outset,
				define,
			);
	if (mirrored === undefined) host.onUnpainted?.(TURNED_REFLECTION, 'approximated');
	return (mirrored ?? '') + drawn;
}

interface TextEffects {
	params: SilhouetteEffectParams;
	blur: number;
	reflection?: SvgReflection | undefined;
}

/** The effects of a run, or `undefined` for plain text. */
function textEffectsOf(style: TextStyle): TextEffects | undefined {
	const shadows: SilhouetteEffectParams['shadows'][number][] = [];
	if ((style.textShadowColor || positive(style.textShadowBlur)) && style.textShadowOpacity !== 0)
		shadows.push({
			offsetX: style.textShadowOffsetX ?? 0,
			offsetY: style.textShadowOffsetY ?? 0,
			blur: Math.max(0, style.textShadowBlur ?? 4) * TEXT_SHADOW_BLUR_TO_CSS,
			color: silhouetteColor(style.textShadowColor, '#000000'),
			opacity: style.textShadowOpacity ?? 0.5,
		});
	if (style.textPresetShadowName && style.textPresetShadowColor) {
		const angle = ((style.textPresetShadowDirection ?? 315) * Math.PI) / 180;
		const distance = style.textPresetShadowDistance ?? 3;
		shadows.push({
			offsetX: Math.cos(angle) * distance,
			offsetY: Math.sin(angle) * distance,
			blur: 4,
			color: silhouetteColor(style.textPresetShadowColor, '#000000'),
			opacity: style.textPresetShadowOpacity ?? 0.5,
		});
	}
	const glow = positive(style.textGlowRadius)
		? {
				...glowCssLengths(style.textGlowRadius),
				color: silhouetteColor(style.textGlowColor, '#ffff00'),
				opacity: Math.min(1, style.textGlowOpacity ?? 0.6),
			}
		: undefined;
	const inner = style.textInnerShadowColor
		? {
				offsetX: style.textInnerShadowOffsetX ?? 0,
				offsetY: style.textInnerShadowOffsetY ?? 0,
				blur: Math.max(0, style.textInnerShadowBlur ?? 3),
				color: silhouetteColor(style.textInnerShadowColor, '#000000'),
				opacity: style.textInnerShadowOpacity ?? 0.5,
			}
		: undefined;
	const blur = Math.max(
		positive(style.textBlurRadius) ? style.textBlurRadius : 0,
		positive(style.textSoftEdgeRadius) ? style.textSoftEdgeRadius : 0,
	);
	const reflection = style.textReflection
		? {
				reflectionStartOpacity: style.textReflectionStartOpacity ?? 0.5,
				reflectionEndOpacity: style.textReflectionEndOpacity,
				reflectionEndPosition: style.textReflectionEndPosition,
				reflectionBlurRadius: style.textReflectionBlur,
				reflectionDistance: style.textReflectionOffset,
				reflectionDirection: style.textReflectionDirection,
				reflectionFadeDirection: style.textReflectionFadeDirection,
				reflectionScaleX: style.textReflectionScaleX,
				reflectionScaleY: style.textReflectionScaleY,
				reflectionSkewX: style.textReflectionSkewX,
				reflectionSkewY: style.textReflectionSkewY,
				reflectionRotation: style.textReflectionRotation,
				reflectionAlignment: style.textReflectionAlignment,
			}
		: undefined;
	return shadows.length || glow || inner || blur || reflection
		? {
				params: { shadows, ...(glow && { glow }), ...(inner && { inner }) },
				blur,
				reflection,
			}
		: undefined;
}

/** `lines` is the band a reflection mirrors; `outset` how far the text can lie outside `box`. */
function withTextEffects(
	markup: string,
	{ params, blur, reflection }: TextEffects,
	box: { width: number; height: number },
	lines: { top: number; bottom: number },
	outset: number,
	{ define, onUnpainted }: EffectHost,
): string {
	const own = blur ? blurred(markup, box, blur, outset, define) : markup;
	const drawn = silhouette(own, box, params, outset, define);
	if (!reflection) return drawn;
	const mirrored = drawReflection(
		own,
		{ x: 0, y: lines.top, width: box.width, height: lines.bottom - lines.top },
		reflection,
		outset,
		define,
	);
	if (mirrored === undefined) onUnpainted?.(TURNED_REFLECTION, 'approximated');
	return (mirrored ?? '') + drawn;
}

/** Runs of one line that differ in their effects are drawn one after another, up to this many. */
const EFFECT_GROUPS = 8;

/**
 * A line of text with the effects of its runs. A filter works on a whole `<text>`, so the line is
 * drawn once per kind of effect with the other runs invisible, which keeps every glyph in place.
 */
function drawTextEffects(
	runs: readonly TextSegment[],
	draw: (runs: readonly TextSegment[]) => string,
	line: { box: { width: number; height: number }; baseline: number; size: number; width: number },
	host: EffectHost,
): string {
	const groups = new Map<string, { effects: TextEffects | undefined; runs: Set<TextSegment> }>();
	for (const run of runs) {
		const effects = run.text.trim() ? textEffectsOf(run.style) : undefined;
		const key = effects ? JSON.stringify(effects) : '';
		const group = groups.get(key) ?? { effects, runs: new Set<TextSegment>() };
		group.runs.add(run);
		groups.set(key, group);
	}
	if (groups.size === 1 && groups.has('')) return draw(runs);
	if (groups.size > EFFECT_GROUPS) {
		host.onUnpainted?.(
			'Effects of text that change many times in one line are not drawn.',
			'approximated',
		);
		return draw(runs);
	}
	const { box, baseline, size, width } = line;
	const outset = Math.max(width, baseline + 2 * size, 2 * size, 2 * size - baseline);
	return [...groups.values()]
		.filter(({ effects, runs: own }) => effects || [...own].some((run) => run.text.trim()))
		.map(({ effects, runs: own }) => {
			const markup = draw(
				groups.size === 1
					? runs
					: runs.map((run): SvgTextSegment => (own.has(run) ? run : { ...run, invisible: true })),
			);
			return effects
				? withTextEffects(
						markup,
						effects,
						box,
						{ top: baseline - 0.95 * size, bottom: baseline + 0.25 * size },
						outset,
						host,
					)
				: markup;
		})
		.join('');
}

/** WordArt, whose glyphs lie along a path or in an envelope, with the effects of its first run. */
function drawWordArtEffects(
	markup: string,
	segments: readonly TextSegment[],
	box: { width: number; height: number },
	host: EffectHost,
): string {
	const effects = segments
		.filter(({ text }) => text.trim())
		.map(({ style }) => textEffectsOf(style));
	const [first] = effects;
	const key = JSON.stringify(first);
	if (effects.some((other) => JSON.stringify(other) !== key))
		host.onUnpainted?.(
			'WordArt with different effects in one text is drawn with those of its start.',
			'approximated',
		);
	return first && markup
		? withTextEffects(
				markup,
				first,
				box,
				{ top: 0, bottom: box.height },
				Math.max(box.width, box.height),
				host,
			)
		: markup;
}

/** The character a picture bullet occupies while its line is laid out. */
const OBJECT_CHARACTER = '\uFFFC';
/** The picture's centre lies this far above the baseline, in shares of the text size. */
const BULLET_CENTRE = 0.25;

/**
 * Picture bullets as drawings in their line. A picture that cannot be drawn becomes a dot, as in
 * the editor. The address was put through the deck's picture reader before.
 */
function pictureBullets(
	segments: readonly TextSegment[],
	bodySize: number,
	{ define, onUnpainted }: EffectHost,
): TextSegment[] {
	return segments.map((segment, index): SvgTextSegment => {
		const bullet = segment.bulletInfo;
		if (
			segment.text !== '' ||
			!bullet ||
			bullet.none ||
			!(bullet.imageDataUrl || bullet.imageRelId)
		)
			return segment;
		const followed = segments.slice(index + 1).find((run) => run.text.trim());
		if (!followed) return segment;
		const textSize = followed.style.fontSize ?? bodySize;
		const size = bulletMarkerFontSize(bullet, textSize) ?? textSize;
		const url = bullet.imageDataUrl;
		if (!url || !/^data:image\//iu.test(url) || !(size > 0)) {
			onUnpainted?.('A picture bullet was drawn as a dot.', 'approximated');
			return { ...segment, text: '\u2022 ' };
		}
		// One pattern for all bullets with this picture: its bytes are written once.
		const pattern = define(
			(id) =>
				`<pattern${attrs({ id, width: 1, height: 1, viewBox: '0 0 100 100' })}><image${attrs({ width: 100, height: 100, href: url })}/></pattern>`,
			`bullet:${url}`,
		);
		return {
			...segment,
			text: OBJECT_CHARACTER,
			drawing: {
				svg: `<rect${attrs({ width: size, height: size, fill: `url(#${pattern})` })}/>`,
				// The gap to the text, for a bullet without a hanging indent.
				widthPx: size * 1.25,
				heightPx: size,
				descentPx: size / 2 - BULLET_CENTRE * textSize,
			},
		};
	});
}

/** What the deck export draws beyond the plain slide drawing. */
export const svgEffects = {
	shape: drawShapeEffects,
	text: drawTextEffects,
	wordArt: drawWordArtEffects,
	compoundLine: drawCompoundLine,
	pictureBullets,
};

export type SvgEffects = typeof svgEffects;
