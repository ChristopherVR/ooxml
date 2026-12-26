import type { TextSegment, TextStyle } from '../../types';
import { isRenderedBulletMarker } from '../../utils/rendered-bullet-marker';

const characterKeys = [
	'bold',
	'italic',
	'underline',
	'underlineStyle',
	'underlineColor',
	'underlineExplicitNone',
	'strikethrough',
	'strikeType',
	'baseline',
	'fontFamily',
	'latinFontThemeToken',
	'fontSize',
	'color',
	'highlightColor',
	'language',
	'altLanguage',
	'characterSpacing',
	'kerning',
	'textCaps',
	'hyperlink',
	'hyperlinkAction',
	'hyperlinkMouseOver',
	'textGlowColor',
	'textShadowColor',
] as const satisfies readonly (keyof TextStyle)[];

/** An unset flag and `false` are the same fact. */
const differs = (left: unknown, right: unknown): boolean =>
	typeof left === 'boolean' || typeof right === 'boolean'
		? Boolean(left) !== Boolean(right)
		: left !== right;

/**
 * Whether the segment is a run of the text. The separator of two paragraphs, which an editor gives
 * the style of a run near it, and the bullet or number shown before a paragraph are not.
 */
export const isTextRun = (segment: TextSegment): boolean =>
	!/^\n*$/u.test(segment.text ?? '') && !isRenderedBulletMarker(segment);

/**
 * Whether an editor gave the run this property: it is not what the file said, or, for a run that
 * came from no file, it is there at all.
 */
export function isOwnRunProperty(segment: TextSegment, key: keyof TextStyle): boolean {
	if (!isTextRun(segment)) return false;
	const { style } = segment;
	const baseline = style?.inheritedRunStyle;
	if (!style || (baseline && !style.authoredRunStyle)) return false;
	return baseline
		? differs(style[key], style.authoredRunStyle?.[key] ?? baseline[key])
		: style[key] !== undefined;
}

/**
 * Whether runs that all look alike say something that the element's own style does not: every word
 * was made bold, red or a link in the text editor, or bold was taken from the only bold word. The
 * slide shows the runs, so the flat text must not replace them, unless their text is stale.
 */
export function hasFormattingOfItsOwn(
	text: string,
	segments: readonly TextSegment[] | undefined,
	textStyle: TextStyle | undefined,
): boolean {
	return (
		!!segments?.some((segment) =>
			characterKeys.some(
				(key) =>
					isOwnRunProperty(segment, key) &&
					(segment.style?.inheritedRunStyle !== undefined ||
						differs(segment.style?.[key], textStyle?.[key])),
			),
		) && segments.map((segment) => segment.text).join('') === text
	);
}

/**
 * Decide, per property, whether a run's `a:rPr` may carry it.
 *
 * ## Why this exists
 *
 * `a:rPr` is a *sparse override* of an inheritance chain, not a description of
 * the run: a run that omits `sz`, `a:solidFill` and `a:latin` takes them from
 * the shape's `a:lstStyle`, then the layout placeholder, then the master
 * `p:txStyles`, then the theme's `a:fontScheme` / `a:clrScheme`
 * (ECMA-376 §21.1.2.3, §19.3.1.40/§19.3.1.42). `<a:latin typeface="+mj-lt"/>`
 * and `<a:schemeClr val="tx1"/>` are LINKS, not values.
 *
 * The load pipeline resolves that chain into one flat {@link TextStyle},
 * because that is what a renderer needs. Writing the flat style back turns
 * every link into a literal: measured on the project's own COM corpus deck,
 * `<a:rPr lang="en-US"/>` came back from a no-op round trip as
 * `<a:rPr sz="6000"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>
 * <a:latin typeface="Aptos Display"/></a:rPr>`. Nothing looks wrong until the
 * user re-themes the deck in PowerPoint and the text refuses to follow.
 *
 * ## The rule
 *
 * Emit a property when the run itself authored it, or when the flat style no
 * longer agrees with the baseline inheritance produced (which is how an EDIT
 * made after load is recognised: editors mutate the flat style and know
 * nothing about either half). Otherwise leave it out and let it inherit,
 * exactly as the source did.
 *
 * When the style carries no baseline the run did not come from a parsed deck:
 * the flat style is then the ONLY description of it, so everything is written
 * and behaviour is unchanged. That covers SDK-built text, fabricated shapes,
 * and every synthetic style a test hands in.
 *
 * @see TextStyle.authoredRunStyle
 * @see PptxHandlerRuntimeSaveParagraphHelpers `authoredPropertyGate` — the
 *      paragraph-scope twin of this decision.
 */
export type RunStyleGate = (...keys: Array<keyof TextStyle>) => boolean;

/**
 * Compare one style key against its baseline, treating `undefined` and
 * `false` as the SAME value for a boolean-typed key.
 *
 * `segmentStyle` is built as `{...runScopedTextStyle, ...segment.style,
 * ...uniformSegmentOverrides}` (see `PptxHandlerRuntimeSaveParagraphs`): a
 * key `segment.style` never sets at all is not overridden by that spread, so
 * a boolean flag another run in the same shape resolved to `false` (e.g.
 * `smartTagClean`, `dirty`, `noProof`) can leak through from
 * `runScopedTextStyle` onto a run that never authored it. `baseline` (the
 * paragraph's `a:defRPr`-derived default) almost never carries these
 * run-metadata flags at all, so the leaked `false` compared against an
 * `undefined` baseline registered as "differs", and `owns()` wrote a
 * `smtClean="0"`/`dirty="0"` the run's own source never had. An unset
 * boolean attribute and an explicit `false` are the same fact for an OOXML
 * boolean attribute (both mean "not set"), so they must compare equal here.
 */
function differsFromBaseline(style: TextStyle, baseline: TextStyle, key: keyof TextStyle): boolean {
	const styleValue = style[key];
	const baselineValue = baseline[key];
	if (typeof styleValue === 'boolean' || typeof baselineValue === 'boolean') {
		return Boolean(styleValue) !== Boolean(baselineValue);
	}
	return styleValue !== baselineValue;
}

/**
 * Build the ownership predicate for one run style. The predicate answers
 * "may `a:rPr` carry any of these keys?", taking several keys at once because
 * a single XML child is often driven by a group of them (`a:latin` by the
 * typeface plus its theme token, `@u` by the style plus the explicit-none
 * marker).
 */
export function createRunStyleGate(style: TextStyle | undefined): RunStyleGate {
	const baseline = style?.inheritedRunStyle;
	if (!style || !baseline) {
		return () => true;
	}
	const authored = style.authoredRunStyle;
	return (...keys) =>
		keys.some((key) => authored?.[key] !== undefined || differsFromBaseline(style, baseline, key));
}
