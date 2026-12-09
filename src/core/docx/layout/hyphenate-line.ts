import { hyphenationPoints, SOFT_HYPHEN, softHyphenIndices } from '../../text/hyphenation';
import type { LayoutHyphenation } from './input';
import type { PlacedToken } from './paragraph-tokens';
import { twips } from '../units';
import { twipsToPx } from './units';

/** Word's default `w:hyphenationZone` when omitted from `settings.xml`: 360 twips (0.25 in = 24 px). */
export const DEFAULT_HYPHENATION_ZONE_PX = twipsToPx(twips(360));

/**
 * Width already used on the current line excluding trailing whitespace that would be trimmed
 * if the line broke before the overflowing word.
 */
export function lineUsedWidthPx(
	placed: readonly PlacedToken[],
	lineWidthPx: number,
	end = placed.length,
): number {
	let trailingSpacePx = 0;
	for (let i = end - 1; i >= 0; i--) {
		const entry = placed[i]!;
		if (entry.token.kind !== 'space') break;
		trailingSpacePx += entry.advancePx ?? entry.widthPx;
	}
	return Math.max(0, lineWidthPx - trailingSpacePx);
}

/**
 * Attempts to split an overflowing word token so its first part plus a visible `-` fits within
 * `availablePx`. Checks explicit soft hyphens (`\u00AD`) first (regardless of `autoHyphenation`),
 * then automatic hyphenation when enabled and permitted by zone and consecutive-hyphen limits.
 */
export function findHyphenSplit<T extends { widthPx: number }>(
	word: string,
	availablePx: number,
	gapPx: number,
	hyphenation: LayoutHyphenation | undefined,
	consecutiveHyphens: number,
	measure: (resumeOffset: number) => T | undefined,
	preferredWidthPx?: number,
	language?: string,
): (T & { automatic: boolean }) | undefined {
	if (availablePx <= 0) return undefined;

	// Explicit soft hyphens (`w:softHyphen` / `\u00AD`) are author-placed break points that apply
	// even when automatic hyphenation is off or suppressed.
	if (word.includes(SOFT_HYPHEN)) {
		const softPoints = softHyphenIndices(word);
		for (let i = softPoints.length - 1; i >= 0; i--) {
			const split = measure(softPoints[i]! + 1);
			if (split && split.widthPx <= availablePx) return { ...split, automatic: false };
		}
		return undefined;
	}

	if (!hyphenation) return undefined;
	const limit = hyphenation.consecutiveLimit ?? 0;
	if (limit > 0 && consecutiveHyphens >= limit) return undefined;

	const zonePx =
		hyphenation.zoneTwips !== undefined
			? twipsToPx(hyphenation.zoneTwips)
			: DEFAULT_HYPHENATION_ZONE_PX;
	if (gapPx <= zonePx) return undefined;

	const french = !!language && /^fr(?:-|$)/iu.test(language);
	// French has no syllable rules to fall back on: without its patterns it is not hyphenated.
	if (french && !hyphenation.englishDictionary) return undefined;
	// After an elision (« l'organisation », « d’un ») only the word that follows is hyphenated.
	const elision = french ? Math.max(word.lastIndexOf("'"), word.lastIndexOf('\u2019')) + 1 : 0;
	const points = hyphenationPoints(word.slice(elision), {
		...(hyphenation.doNotHyphenateCaps && { doNotHyphenateCaps: true }),
		...(hyphenation.englishDictionary &&
			(french || !language || /^en(?:-US)?$/iu.test(language)) && {
				dictionary: hyphenation.englishDictionary,
				...(language && { language }),
			}),
	}).map((point) => point + elision);
	let best: T | undefined;
	for (let i = points.length - 1; i >= 0; i--) {
		const split = measure(points[i]!);
		if (!split || split.widthPx > availablePx) continue;
		if (preferredWidthPx === undefined) return { ...split, automatic: true };
		if (
			!best ||
			Math.abs(split.widthPx - preferredWidthPx) < Math.abs(best.widthPx - preferredWidthPx)
		)
			best = split;
	}
	return best && { ...best, automatic: true };
}
