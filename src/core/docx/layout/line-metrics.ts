import { fontMetrics, type LayoutFontSpec, type TextMeasurer } from './measure';
import type { BreakToken } from './text-breaks';
import type { LayoutParagraph, LayoutRun } from './input';
import { DEFAULT_FONT_SIZE_PT, ptToPx, twipsToPx } from './units';
import { fontOf, type PlacedToken } from './paragraph-tokens';
import { contentControlTagMetrics } from './content-control-tag-metrics';

/** How far superscript text is raised and subscript lowered, as a share of the run's size. */
const SUPER_RAISE = 0.33;
const SUB_DROP = 0.14;

/**
 * The room a `w14:shadow` takes above and below its text: 0.34 of the blur radius, moved down by
 * the same share of the offset's vertical part. Fits Word's measured line steps for blur radii of
 * 0, 4 and 8 pt and distances of 0, 3 and 6 pt at 45 degrees (#397).
 */
function shadowRoomPx(shadow: LayoutRun['textShadow']): { above: number; below: number } {
	if (!shadow) return { above: 0, below: 0 };
	const emuToPx = 96 / 914400;
	const blur = shadow.blurRad * emuToPx;
	const drop = shadow.dist * emuToPx * Math.sin(((shadow.dir / 60000) * Math.PI) / 180);
	return {
		above: Math.max(0, 0.34 * (blur - drop)),
		below: Math.max(0, 0.34 * (blur + drop)),
	};
}

const tagExtent = {
	above: ptToPx(contentControlTagMetrics.lineAscentPt),
	below: ptToPx(contentControlTagMetrics.lineDescentPt),
	ascent: ptToPx(contentControlTagMetrics.boxAscentPt),
	descent: ptToPx(contentControlTagMetrics.boxHeightPt - contentControlTagMetrics.boxAscentPt),
};

/** Where a token's box sits relative to the baseline: its extent above and below it. */
export function tokenExtent(
	token: BreakToken,
	paragraph: LayoutParagraph,
	fonts: LayoutFontSpec[],
	measurer: TextMeasurer,
	forLine = false,
): { above: number; below: number; ascent: number; descent: number } {
	const run = paragraph.runs[token.runIndex];
	if (token.kind === 'object' && run?.object) {
		// A horizontal line's room ends at the line's bottom, which is at least the run's own line.
		if (run.object.rule) {
			const { ascent, descent } = fontMetrics(
				measurer,
				fonts[token.runIndex] ?? fontOf({ text: '' }),
			);
			const above = Math.max(ascent, run.object.heightPx - descent);
			return { above, below: descent, ascent: above, descent };
		}
		const below = Math.min(run.object.descentPx ?? 0, run.object.heightPx);
		const above = run.object.heightPx - below;
		const effect = run.object.inlineEffectExtentPx;
		if (effect) {
			// The baseline is below the bottom effect. The top effect only increases the line box.
			return {
				above: above + (effect.bottom ?? 0) + (forLine ? (effect.top ?? 0) : 0),
				below,
				ascent: above,
				descent: below,
			};
		}
		return { above, below, ascent: above, descent: below };
	}
	if (run?.contentControlTag) return tagExtent;
	const font = fonts[token.runIndex] ?? fontOf({ text: '' });
	const { ascent, descent } = fontMetrics(
		measurer,
		forLine && run?.script
			? { ...font, sizePx: ptToPx(run.fontSizePt ?? DEFAULT_FONT_SIZE_PT) }
			: font,
	);
	const size = ptToPx(run?.fontSizePt ?? DEFAULT_FONT_SIZE_PT);
	const scriptShift =
		run?.script === 'super' ? SUPER_RAISE * size : run?.script === 'sub' ? -SUB_DROP * size : 0;
	const shift = scriptShift + (run?.positionPx ?? 0);
	if (forLine) {
		// A script measures at its unscaled size for line height. Its rise or drop only moves the glyph.
		const lineShift = run?.positionPx ?? 0;
		const room = shadowRoomPx(run?.textShadow);
		const border = run?.textBorder;
		const inset = border ? border.widthPx + border.spacePx : 0;
		return {
			above: ascent + lineShift + room.above + inset,
			below: descent - lineShift + room.below + inset,
			ascent,
			descent,
		};
	}
	return { above: ascent + shift, below: descent - shift, ascent, descent };
}

/** Where Word puts the baseline of a line with exact spacing, as a share of the line height. */
const EXACT_BASELINE_RATIO = 0.8;

/**
 * A line's height and baseline: the tallest extent above and below the baseline over its tokens
 * (inline pictures sit on the baseline), scaled by the paragraph's line spacing. At-least
 * spacing adds its extra space above the text, so the baseline sits one descent above the line's
 * bottom; exact spacing puts the baseline at 80 % of the line height. Multiple spacing above single (`w:lineRule="auto"`, `w:line` > 240) adds it
 * below the text instead: Word keeps the baseline one ascent below the line's top and lets that
 * extra space (`extraBelowPx`) of a page's last line run past the bottom margin (#360).
 */
export function lineMetrics(
	placed: PlacedToken[],
	fonts: LayoutFontSpec[],
	paragraph: LayoutParagraph,
	measurer: TextMeasurer,
): { heightPx: number; baselinePx: number; extraBelowPx: number; uncountedPx: number } {
	const empty = placed.length
		? undefined
		: fontMetrics(measurer, paragraph.emptyLineFont ?? fonts[0] ?? fontOf({ text: '' }));
	let above = empty?.ascent ?? 0;
	let below = empty?.descent ?? 0;
	// Tags Word does not count when it breaks a line (#415) keep their place above the baseline but
	// add nothing to the paragraph's height (#427): the lift is returned as `uncountedPx`, and the
	// paragraph takes it off its last line, not off the line that holds the tag (#434).
	let countedAbove = above;
	let objectAscent = 0;
	let objectDescent = 0;
	let textSizePx = 0;
	let marker: { above: number; below: number; sizePx: number } | undefined;
	// A run that holds only spaces or tabs does not make a line taller than its other text (#393, #602).
	const spaceOnly = (token: BreakToken) =>
		(token.kind === 'space' || token.kind === 'tab') &&
		!paragraph.runs[token.runIndex]?.text.trim();
	const hasText = placed.some(
		({ token }) => !spaceOnly(token) && !paragraph.runs[token.runIndex]?.marker,
	);
	// An empty numbered paragraph is at least as tall as its paragraph mark's font (#603).
	if (!empty && !hasText && paragraph.emptyLineFont) {
		const markMetrics = fontMetrics(measurer, paragraph.emptyLineFont);
		above = Math.max(above, markMetrics.ascent);
		below = Math.max(below, markMetrics.descent);
		countedAbove = Math.max(countedAbove, markMetrics.ascent);
	}
	for (const { token } of placed) {
		const run = paragraph.runs[token.runIndex];
		if (hasText && spaceOnly(token)) continue;
		const metrics = run?.object?.noteSeparator
			? fontMetrics(measurer, fonts[token.runIndex] ?? fontOf(run))
			: undefined;
		const extent = metrics
			? { above: metrics.ascent, below: metrics.descent }
			: tokenExtent(token, paragraph, fonts, measurer, true);
		const sizePx = run?.script
			? ptToPx(run.fontSizePt ?? DEFAULT_FONT_SIZE_PT)
			: (fonts[token.runIndex]?.sizePx ?? 0);
		if (run?.marker) {
			marker = { ...extent, sizePx };
			continue;
		}
		if (token.kind === 'object' && !metrics) {
			objectAscent = Math.max(objectAscent, extent.above);
			objectDescent = Math.max(objectDescent, extent.below);
		} else {
			textSizePx = Math.max(textSizePx, sizePx);
		}
		above = Math.max(above, extent.above);
		below = Math.max(below, extent.below);
		if (!run?.contentControlTagUncounted) countedAbove = Math.max(countedAbove, extent.above);
	}
	countedAbove = Math.min(countedAbove, above);
	// A list label that raises the baseline keeps the text's descent when that is deeper (#395:
	// Word takes the larger descent of the label and the text at the same size), and an
	// oversized label adds room above the text without increasing its descent.
	if (marker && marker.above > above) {
		const markerDescent =
			textSizePx && marker.sizePx > textSizePx ? below : Math.max(marker.below, below);
		below = Math.max(markerDescent, objectDescent, above + below - marker.above);
		above = marker.above;
		countedAbove = Math.max(countedAbove, above);
	}
	const lift = above - countedAbove;
	above = countedAbove;
	const natural = above + below;
	const rule = paragraph.lineSpacingRule ?? 'auto';
	const spacingTwips = paragraph.lineSpacingTwips;
	const grid = paragraph.lineGridPitchPx;
	if (grid && rule !== 'exact') {
		// Fit the natural line in whole slots, then apply the requested spacing as a lower bound.
		const naturalOnGrid = Math.max(1, Math.ceil(natural / grid - 1e-9)) * grid;
		const minimum =
			rule === 'atLeast'
				? spacingTwips === undefined
					? 0
					: twipsToPx(spacingTwips)
				: grid * ((spacingTwips ?? 240) / 240);
		const heightPx = Math.max(naturalOnGrid, minimum);
		const baselinePx =
			rule === 'atLeast'
				? heightPx - below - (naturalOnGrid - natural) / 2
				: above + (heightPx - natural) / 2;
		return {
			heightPx: heightPx + lift,
			baselinePx: baselinePx + lift,
			extraBelowPx: 0,
			uncountedPx: lift,
		};
	}
	if (rule !== 'exact' && rule !== 'atLeast') {
		const multiple = (spacingTwips ?? 240) / 240;
		const token =
			multiple > 1 && placed.length === 1 && objectAscent === above ? placed[0]?.token : undefined;
		const run = token?.kind === 'object' ? paragraph.runs[token.runIndex] : undefined;
		const object = run?.object;
		let scaled = natural * multiple;
		if (
			token &&
			run &&
			object &&
			(object.textBox || (!object.chart && object.contentType.startsWith('image/')))
		) {
			// Word 2010 and earlier use the paragraph mark. Newer modes use the picture run.
			const leadingFont =
				object.textBox || paragraph.usePictureRunFontForLeading
					? (fonts[token.runIndex] ?? fontOf(run))
					: (paragraph.emptyLineFont ?? fontOf({ text: '' }));
			const { ascent, descent } = fontMetrics(measurer, leadingFont);
			scaled = natural + Math.min(natural, ascent + descent) * (multiple - 1);
		}
		const heightPx = Math.max(objectAscent + below, scaled);
		const extraBelowPx = Math.max(0, heightPx - natural);
		return {
			heightPx: heightPx + lift,
			baselinePx: heightPx - below - extraBelowPx + lift,
			extraBelowPx,
			uncountedPx: lift,
		};
	}
	if (rule === 'exact' && spacingTwips != null) {
		// Word puts the baseline of an exact line at 80 % of its height, whatever the font (#419).
		const heightPx = twipsToPx(spacingTwips);
		return {
			heightPx,
			baselinePx: heightPx * EXACT_BASELINE_RATIO,
			extraBelowPx: 0,
			uncountedPx: 0,
		};
	}
	const heightPx =
		rule === 'exact'
			? natural
			: Math.max(natural, spacingTwips != null ? twipsToPx(spacingTwips) : 0);
	return {
		heightPx: heightPx + lift,
		baselinePx: heightPx - below + lift,
		extraBelowPx: 0,
		uncountedPx: lift,
	};
}
