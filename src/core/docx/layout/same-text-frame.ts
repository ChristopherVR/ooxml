import type { LayoutTextFrame } from './input';

/** Whether two consecutive paragraphs belong to the same Word text frame. */
export function sameTextFrame(
	a: LayoutTextFrame | undefined,
	b: LayoutTextFrame | undefined,
): boolean {
	if (!a || !b) return false;
	return (
		a.widthPx === b.widthPx &&
		a.heightPx === b.heightPx &&
		a.heightRule === b.heightRule &&
		a.relativeFromH === b.relativeFromH &&
		a.alignH === b.alignH &&
		a.offsetXPx === b.offsetXPx &&
		a.relativeFromV === b.relativeFromV &&
		a.alignV === b.alignV &&
		a.offsetYPx === b.offsetYPx &&
		a.hSpacePx === b.hSpacePx &&
		a.vSpacePx === b.vSpacePx &&
		a.wrapSideWidthPx === b.wrapSideWidthPx &&
		a.wrap === b.wrap
	);
}
