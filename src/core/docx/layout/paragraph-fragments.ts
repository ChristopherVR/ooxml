import { definedProps } from '../defined-props';
import { visibleHyphenText, type PlacedToken } from './paragraph-tokens';
import type { LayoutFragment } from './result';
import type { LayoutParagraph } from './input';

export function buildFragments(
	tokensOnLine: PlacedToken[],
	paragraph: LayoutParagraph,
): LayoutFragment[] {
	const fragments: LayoutFragment[] = [];
	let x = 0;
	for (const [
		index,
		{ token, widthPx, displayText, leader, xOffsetPx, advancePx, kernAfterPx },
	] of tokensOnLine.entries()) {
		const run = paragraph.runs[token.runIndex];
		const border = run?.textBorder;
		const inset = border ? border.widthPx + border.spacePx : 0;
		if (tokensOnLine[index - 1]?.token.runIndex !== token.runIndex) x += inset;
		const text = visibleHyphenText(
			displayText ?? (token.kind === 'word' || token.kind === 'space' ? token.text : ''),
		);
		fragments.push({
			text,
			xPx: x + (xOffsetPx ?? 0),
			widthPx,
			runIndex: token.runIndex,
			...definedProps({
				bold: run?.bold,
				italic: run?.italic,
				fontFamily: run?.fontFamily,
				fontFallback: run?.fontFallback,
				fontSizePt: run?.fontSizePt,
				contentControlTag: run?.contentControlTag,
				blockContentControlTag: run?.blockContentControlTag,
				textScalePercent: run?.textScalePercent,
				ligatures: run?.ligatures,
				smallCaps: run?.smallCaps,
				characterSpacingPx: run?.characterSpacingPx,
				kerningThresholdPt: run?.kerningThresholdPt,
			}),
			...(kernAfterPx ? { kernAfterPx } : {}),
			...(leader ? { leader } : {}),
			...(run?.script ? { script: run.script } : {}),
			...(run?.color ? { color: run.color } : {}),
			...(run?.background ? { background: run.background } : {}),
			...(border ? { textBorder: border } : {}),
			...(run?.reviewStyle ? { reviewStyle: run.reviewStyle } : {}),
			...(run?.mergeField ? { mergeField: true } : {}),
			...(run?.underline ? { underline: true } : {}),
			...(run?.strike ? { strike: true } : {}),
			...(token.kind === 'object' && run?.object
				? { object: run.object.rule ? { ...run.object, widthPx } : run.object }
				: {}),
		});
		x += advancePx ?? widthPx;
		if (tokensOnLine[index + 1]?.token.runIndex !== token.runIndex) x += inset;
	}
	return fragments;
}

/**
 * Stretches (or squeezes) the spaces from fragment `from` on so the line fills `width`. Word
 * adjusts only the spaces after a line's last tab and leaves the text before it alone (#442).
 */
function justify(fragments: LayoutFragment[], width: number, from: number): LayoutFragment[] {
	const spaceIndices = fragments
		.map((f, i) => (f.text === ' ' && i >= from ? i : -1))
		.filter((i) => i >= 0);
	if (!spaceIndices.length || !fragments.length) return fragments;
	const natural = fragments.at(-1)!.xPx + fragments.at(-1)!.widthPx;
	// A line that was fitted by squeezing its spaces has a negative remainder.
	const extra = (width - natural) / spaceIndices.length;
	if (extra === 0) return fragments;
	let shift = 0;
	return fragments.map((fragment, index) => {
		const placedFragment = { ...fragment, xPx: fragment.xPx + shift };
		if (spaceIndices.includes(index)) {
			placedFragment.widthPx += extra;
			shift += extra;
		}
		return placedFragment;
	});
}

export function alignFragments(
	fragments: LayoutFragment[],
	width: number,
	skipExpansion: boolean,
	effectiveAlign: 'left' | 'right' | 'center' | 'justify',
	squeezed = false,
	/** The first fragment after the line's last tab: justification adjusts only the spaces from it. */
	afterTab = 0,
	/** The text after that tab ends at the line's end (its tab could not fit it, #442). */
	flushTab = false,
): LayoutFragment[] {
	if (!fragments.length) return fragments;
	const natural = fragments.at(-1)!.xPx + fragments.at(-1)!.widthPx;
	if (effectiveAlign === 'justify' && (!skipExpansion || (squeezed && natural > width)))
		return justify(fragments, width, afterTab);
	if (flushTab)
		return fragments.map((f, i) =>
			i < afterTab ? f : { ...f, xPx: f.xPx + Math.max(0, width - natural) },
		);
	const offset =
		effectiveAlign === 'center'
			? Math.max(0, width - natural) / 2
			: effectiveAlign === 'right'
				? Math.max(0, width - natural)
				: 0;
	return offset === 0 ? fragments : fragments.map((f) => ({ ...f, xPx: f.xPx + offset }));
}
