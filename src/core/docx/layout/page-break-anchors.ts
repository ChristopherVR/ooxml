import type { LayoutParagraph } from './input';
import { sourceLengthOf } from './paragraph-tokens';
import type { Exclusion } from './wrap';

/**
 * `exclusions` without the paragraph's own objects that a page break parts from its text at
 * `sourceStart`: they are on another page, though the flow re-anchors them to the paragraph.
 */
export function withoutOwnPastPageBreak(
	paragraph: LayoutParagraph,
	sourceStart: number,
	exclusions: readonly Exclusion[],
): readonly Exclusion[] {
	const starts: number[] = [];
	let offset = 0;
	for (const run of paragraph.runs) {
		if (!run.synthetic) offset += sourceLengthOf(run);
		if (run.breakAfter === 'page') starts.push(offset);
	}
	if (!starts.length) return exclusions;
	const pageOf = (at: number) => starts.filter((start) => start <= at).length;
	const page = pageOf(sourceStart);
	const elsewhere = new Set(
		paragraph.floats?.flatMap((float, index) =>
			float.sourceOffset === undefined || pageOf(float.sourceOffset) === page
				? []
				: [float.index ?? index],
		),
	);
	return exclusions.filter(
		(item) =>
			item.anchorParagraphId !== paragraph.id ||
			item.anchorFloatIndex === undefined ||
			!elsewhere.has(item.anchorFloatIndex),
	);
}
