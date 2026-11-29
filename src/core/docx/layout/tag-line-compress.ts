import type { LayoutFragment } from './result';

/**
 * Word breaks a line without the width of the tags that follow an untagged content control, so the
 * line can be wider than the text area. It then draws the line compressed to end at the margin,
 * tags at their normal width (Word 16, measured on its PDFs in 1/600 inch rows, issue #415): each
 * space first gives up a quarter of its width; every glyph, letter or space and whatever its width
 * or run, then loses the same whole number of rows; and the rows left over are taken one a glyph
 * from the line's end backwards.
 */
const ROW_PX = 0.16;

export function compressTagLine(fragments: LayoutFragment[], widthPx: number): LayoutFragment[] {
	const glyphs = (fragment: LayoutFragment) =>
		fragment.contentControlTag || fragment.object || fragment.leader
			? 0
			: [...fragment.text].length;
	// The spaces that end the line hang past the margin.
	let end = fragments.length;
	while (end && !fragments[end - 1]!.text.trim() && glyphs(fragments[end - 1]!)) end--;
	const space = (fragment: LayoutFragment) => (fragment.text === ' ' ? fragment.widthPx / 4 : 0);
	let count = 0;
	let room = 0;
	for (const fragment of fragments.slice(0, end)) {
		count += glyphs(fragment);
		room += space(fragment);
	}
	const last = fragments[end - 1];
	const excess = last ? last.xPx + last.widthPx - widthPx : 0;
	if (excess <= 0 || !count) return fragments;
	const share = Math.min(1, excess / room || 0);
	let rows = Math.round((excess - room * share) / ROW_PX);
	const level = Math.floor(rows / count);
	rows -= level * count;
	const cuts = fragments.map((fragment, index) => {
		const n = index < end ? glyphs(fragment) : 0;
		return { n, rows: level * n };
	});
	for (let index = end; index-- && rows > 0;) {
		const more = Math.min(cuts[index]!.n, rows);
		cuts[index]!.rows += more;
		rows -= more;
	}
	let shift = 0;
	return fragments.map((fragment, index) => {
		const { n, rows: cut } = cuts[index]!;
		const placed = { ...fragment, xPx: fragment.xPx - shift };
		if (!n) return placed;
		const px = cut * ROW_PX + space(fragment) * share;
		shift += px;
		return {
			...placed,
			widthPx: fragment.widthPx - px,
			...(cut > 0 && { tagCut: { level, tail: cut - level * n } }),
			...(fragment.text !== ' ' && {
				characterSpacingPx: (fragment.characterSpacingPx ?? 0) - px / n,
			}),
		};
	});
}
