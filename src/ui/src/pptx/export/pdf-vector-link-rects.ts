import type { LinkItem } from 'ooxml-core/pdf/write';

type LinkRect = LinkItem['rect'];

/** Join touching ranges on one line without covering an unlinked gap or another line. */
export function joinLinkRects(a: LinkRect, b: LinkRect, writingMode: string): LinkRect | undefined {
	const vertical = /^(vertical|sideways)/.test(writingMode);
	const [lineStart, lineEnd, start, end] = vertical
		? ([0, 2, 1, 3] as const)
		: ([1, 3, 0, 2] as const);
	const tolerance = 0.25;
	if (
		Math.abs(a[lineStart] - b[lineStart]) >= tolerance ||
		Math.abs(a[lineEnd] - b[lineEnd]) >= tolerance ||
		a[start] > b[end] + tolerance ||
		b[start] > a[end] + tolerance
	) {
		return undefined;
	}
	return [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[2], b[2]), Math.max(a[3], b[3])];
}
