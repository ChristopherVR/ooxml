/**
 * The text of a right-to-left override (`w:bdo`) whose letters are left-to-right ones: it is drawn
 * from its last letter to its first, and a PDF reader has no way to tell. Such a part of a line is
 * wrapped in a `Span` whose `ActualText` is the text as it is written.
 *
 * Hebrew and Arabic text gets no `ActualText`: PDFium (Chrome and Edge), MuPDF and Xpdf take the
 * text of a page to be in the order it is drawn and reverse right-to-left letters themselves, those
 * of an `ActualText` too, so one in reading order comes out backwards. DOM-free.
 */
import type { LayoutFragment } from '../layout/index';
import { hasRtlCharacters } from '../../text/bidi';

/** Whether the fragment draws left-to-right letters or digits from right to left. */
const isOverridden = (fragment: LayoutFragment): boolean =>
	fragment.bidiDirection === 'rtl' &&
	!!fragment.bidiOverride &&
	!fragment.object &&
	!fragment.tab &&
	!fragment.contentControlTag &&
	!hasRtlCharacters(fragment.text);

/**
 * The overridden parts of a line in visual order: the index of the first and last fragment and the
 * text they read as. Only neighbours with the same `keyOf` (a link and the text around it differ)
 * share a part.
 */
export function overriddenParts(
	fragments: readonly LayoutFragment[],
	keyOf: (fragment: LayoutFragment) => string,
): { first: number; last: number; text: string }[] {
	const parts: { first: number; last: number; text: string }[] = [];
	for (let first = 0; first < fragments.length; first++) {
		const start = fragments[first]!;
		if (!isOverridden(start)) continue;
		const key = keyOf(start);
		let last = first;
		let text = start.text;
		for (let next = fragments[last + 1]; next; next = fragments[last + 1]) {
			if (!isOverridden(next) || keyOf(next) !== key) break;
			text = next.text + text;
			last++;
		}
		// The space after the last word is drawn with it (`paintParagraph`).
		const after = fragments[last + 1];
		if (after?.text && !after.object && !after.tab && !after.text.trim()) text += ' ';
		if (/[\p{L}\p{N}]/u.test(text)) parts.push({ first, last, text });
		first = last;
	}
	return parts;
}
