// Its own module: only the deck export needs it, which is loaded on demand.
import type { ShapeStyle } from '../core/types/shape-style';
import type { TextSegment, TextStyle } from '../core/types/text';
import { bulletMarkerFontSize } from '../editor/render/bullet-marker-size';
import { glowCssLengths, TEXT_SHADOW_BLUR_TO_CSS } from '../editor/render/effect-profile';
import { silhouetteColor, type SilhouetteEffectParams } from '../editor/render/silhouette-filter';
import { drawCompoundLine } from './svg-compound-line';
import { blurred, positive, silhouette, type EffectHost } from './svg-object-effects';
import { drawReflection, type SvgReflection } from './svg-reflection';
import type { SvgTextSegment } from './svg-text-runs';
import { svgAttributes as attrs } from './svg-xml';

const TURNED_REFLECTION = 'A reflection with a turn of its own is drawn without it.';

interface TextEffects {
	params: SilhouetteEffectParams;
	blur: number;
	reflection?: (SvgReflection & Pick<ShapeStyle, 'reflectionRotation'>) | undefined;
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
	if (reflection.reflectionRotation) onUnpainted?.(TURNED_REFLECTION, 'approximated');
	const mirrored = drawReflection(
		own,
		{ x: 0, y: lines.top, width: box.width, height: lines.bottom - lines.top },
		reflection,
		outset,
		define,
	);
	return mirrored + drawn;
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

/** What the deck export draws of texts and lines beyond the plain slide drawing. */
export const svgEffects = {
	text: drawTextEffects,
	wordArt: drawWordArtEffects,
	compoundLine: drawCompoundLine,
	pictureBullets,
};

export type SvgEffects = typeof svgEffects;
