import { bidiVisualOrder, hasRtlCharacters, resolveBidiFragments } from '../../text/bidi';
import { visibleHyphenText, type PlacedToken } from './paragraph-tokens';
import type { LayoutFragment } from './result';
import type { LayoutParagraph, LayoutRun } from './input';

type RunFragmentStyle = Partial<Omit<LayoutFragment, 'text' | 'xPx' | 'widthPx' | 'runIndex'>>;

function runStyleTemplate(run: LayoutRun): RunFragmentStyle {
	const style: RunFragmentStyle = {};
	if (run.textRunProperties !== undefined) style.textRunProperties = run.textRunProperties;
	if (run.bold !== undefined) style.bold = run.bold;
	if (run.italic !== undefined) style.italic = run.italic;
	if (run.fontFamily !== undefined) style.fontFamily = run.fontFamily;
	if (run.authoredFontFamily !== undefined) style.authoredFontFamily = run.authoredFontFamily;
	if (run.fontFallback !== undefined) style.fontFallback = run.fontFallback;
	if (run.fontSizePt !== undefined) style.fontSizePt = run.fontSizePt;
	if (run.contentControlTag !== undefined) style.contentControlTag = run.contentControlTag;
	if (run.blockContentControlTag !== undefined)
		style.blockContentControlTag = run.blockContentControlTag;
	if (run.textScalePercent !== undefined) style.textScalePercent = run.textScalePercent;
	if (run.ligatures !== undefined) style.ligatures = run.ligatures;
	if (run.textScene3d !== undefined) style.textScene3d = run.textScene3d;
	if (run.smallCaps !== undefined) style.smallCaps = run.smallCaps;
	if (run.characterSpacingPx !== undefined) style.characterSpacingPx = run.characterSpacingPx;
	if (run.kerningThresholdPt !== undefined) style.kerningThresholdPt = run.kerningThresholdPt;
	if (run.script) style.script = run.script;
	if (run.color) style.color = run.color;
	if (run.background) style.background = run.background;
	if (run.textBorder) style.textBorder = run.textBorder;
	if (run.reviewStyle) style.reviewStyle = run.reviewStyle;
	if (run.mergeField) style.mergeField = true;
	if (run.underline) style.underline = true;
	if (run.strike) style.strike = true;
	return style;
}

export function buildFragments(
	tokensOnLine: PlacedToken[],
	paragraph: LayoutParagraph,
): LayoutFragment[] {
	const count = tokensOnLine.length;
	const fragments: LayoutFragment[] = new Array(count);
	const runs = paragraph.runs;
	let lastRunIndex = -1;
	let cachedStyle: RunFragmentStyle | undefined;
	let x = 0;
	let previousTabStop: number | undefined;
	for (let index = 0; index < count; index++) {
		const entry = tokensOnLine[index]!;
		const token = entry.token;
		const runIndex = token.runIndex;
		const run = runs[runIndex];
		const border = run?.textBorder;
		const inset = border ? border.widthPx + border.spacePx : 0;
		if (index === 0 || tokensOnLine[index - 1]!.token.runIndex !== runIndex) x += inset;
		const raw =
			entry.displayText ?? (token.kind === 'word' || token.kind === 'space' ? token.text : '');
		const text = raw.includes('\u00ad') || raw.includes('\u2011') ? visibleHyphenText(raw) : raw;
		if (runIndex !== lastRunIndex) {
			lastRunIndex = runIndex;
			cachedStyle = run ? runStyleTemplate(run) : undefined;
		}
		const fragment: LayoutFragment = cachedStyle
			? {
					...cachedStyle,
					text,
					xPx: x + (entry.xOffsetPx ?? 0),
					widthPx: entry.widthPx,
					runIndex,
				}
			: {
					text,
					xPx: x + (entry.xOffsetPx ?? 0),
					widthPx: entry.widthPx,
					runIndex,
				};
		if (entry.kernAfterPx) fragment.kernAfterPx = entry.kernAfterPx;
		if (raw.includes('\u2011')) fragment.nonBreakingHyphen = true;
		if (token.kind === 'tab') {
			fragment.tab = true;
			if (entry.positionalTab) fragment.positionalTab = entry.positionalTab;
			if (entry.leader) {
				fragment.leader = entry.leader;
				if (previousTabStop !== undefined) fragment.leaderPreviousStopPx = previousTabStop;
			}
			previousTabStop = entry.leader ? undefined : x + (entry.advancePx ?? entry.widthPx);
		}
		if (token.kind === 'object' && run?.object) {
			fragment.object = run.object.rule ? { ...run.object, widthPx: entry.widthPx } : run.object;
		}
		fragments[index] = fragment;
		x += entry.advancePx ?? entry.widthPx;
		if (index + 1 === count || tokensOnLine[index + 1]!.token.runIndex !== runIndex) x += inset;
	}
	return fragments;
}

/**
 * Stretches (or squeezes) the spaces from fragment `from` on so the line fills `width`. Word
 * adjusts only the spaces after a line's last tab and leaves the text before it alone (#442).
 */
function justify(fragments: LayoutFragment[], width: number, from: number): LayoutFragment[] {
	const count = fragments.length;
	if (!count) return fragments;
	let spaceCount = 0;
	for (let i = from; i < count; i++) {
		if (fragments[i]!.text === ' ') spaceCount++;
	}
	if (!spaceCount) return fragments;
	const last = fragments[count - 1]!;
	const natural = last.xPx + last.widthPx;
	// A line that was fitted by squeezing its spaces has a negative remainder.
	const extra = (width - natural) / spaceCount;
	if (extra === 0) return fragments;
	let shift = 0;
	for (let i = from; i < count; i++) {
		const fragment = fragments[i]!;
		if (shift !== 0) fragment.xPx += shift;
		if (fragment.text === ' ') {
			fragment.widthPx += extra;
			shift += extra;
		}
	}
	return fragments;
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
	const count = fragments.length;
	if (!count) return fragments;
	const last = fragments[count - 1]!;
	const natural = last.xPx + last.widthPx;
	if (effectiveAlign === 'justify' && (!skipExpansion || (squeezed && natural > width)))
		return justify(fragments, width, afterTab);
	if (flushTab) {
		const shift = Math.max(0, width - natural);
		if (shift !== 0) {
			for (let i = afterTab; i < count; i++) fragments[i]!.xPx += shift;
		}
		return fragments;
	}
	const offset =
		effectiveAlign === 'center'
			? Math.max(0, width - natural) / 2
			: effectiveAlign === 'right'
				? Math.max(0, width - natural)
				: 0;
	if (offset !== 0) {
		for (let i = 0; i < count; i++) fragments[i]!.xPx += offset;
	}
	return fragments;
}

/**
 * Applies UAX #9 visual ordering to a line's fragments when the paragraph is RTL or any fragment
 * uses `w:dir`, `w:bdo`, run-level RTL, or strong RTL characters. Recomputes fragment `xPx` in
 * visual left-to-right order while preserving each fragment's width.
 */
export function reorderBidiFragments(
	fragments: LayoutFragment[],
	paragraph: LayoutParagraph,
): LayoutFragment[] {
	const count = fragments.length;
	if (count === 0) return fragments;
	const baseDirection = paragraph.direction === 'rtl' ? 'rtl' : 'ltr';
	let needsBidi = baseDirection === 'rtl';
	if (!needsBidi) {
		for (let i = 0; i < count; i++) {
			const frag = fragments[i]!;
			const run = paragraph.runs[frag.runIndex];
			if (run?.bidiControls?.length || run?.rtl || hasRtlCharacters(frag.text)) {
				needsBidi = true;
				break;
			}
		}
	}
	if (!needsBidi) return fragments;

	const resolved = resolveBidiFragments(
		fragments.map((frag) => {
			const run = paragraph.runs[frag.runIndex];
			return {
				text: frag.text,
				...(run?.bidiControls ? { bidiControls: run.bidiControls } : {}),
				...(run?.rtl ? { rtl: true } : {}),
			};
		}),
		baseDirection,
	);

	// Annotate each fragment with its resolved visual direction and override flag.
	for (let i = 0; i < count; i++) {
		const frag = fragments[i]!;
		const info = resolved[i]!;
		frag.bidiDirection = info.direction;
		if (info.override) frag.bidiOverride = true;
	}

	const order = bidiVisualOrder(resolved.map((r) => r.level));
	let changed = false;
	for (let i = 0; i < count; i++) {
		if (order[i] !== i) {
			changed = true;
			break;
		}
	}
	if (!changed) return fragments;

	const reordered: LayoutFragment[] = new Array(count);
	let x = fragments[0]!.xPx;
	for (let i = 0; i < count; i++) {
		const frag = fragments[order[i]!]!;
		frag.xPx = x;
		x += frag.widthPx;
		reordered[i] = frag;
	}
	return reordered;
}
