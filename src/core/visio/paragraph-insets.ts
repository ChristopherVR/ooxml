import type { VisioParagraph, VisioText } from './model';

/** A negative margin widens the box to the right. Tabs start at the edge of that wider box. */
export function visioLineMargin(
	{ left, right }: VisioText['margins'],
	side: 'left' | 'right',
): number {
	return side === 'left' ? Math.max(0, left) : right + Math.min(0, left);
}

/** Negative IndLeft and IndRight are limited by the named margins, even in RTL. */
const indented = (indent: number, margin: number): number =>
	indent < 0 ? Math.max(indent, -margin) : indent;

/** Distances from the starting and ending edges of a paragraph (`negative-margins-native.md`). */
export function visioParagraphInsets(
	margins: VisioText['margins'],
	{ direction, indentLeft, indentRight, indentFirst }: VisioParagraph,
	width: number,
) {
	const { left, right } = margins;
	const rtl = direction === 'rtl';
	// Visio compares the leading indent plus both margins with the space between them.
	// Keep this order of addition: at the limit a rounding difference resets the indent.
	const available = width - left - right;
	const room = available - left - right;
	const indent =
		indentLeft > 0 && indentLeft + left + right > available
			? Math.max(0, width - 2 * left)
			: indented(indentLeft, left);
	const trailing =
		indentRight > 0
			? Math.min(indentRight, Math.max(0, room - indent))
			: indented(indentRight, right);
	const first =
		indentFirst < 0
			? Math.max(indent + indentFirst, -left)
			: indent + Math.min(indentFirst, Math.max(0, room - indent - trailing));
	return {
		origin: visioLineMargin(margins, rtl ? 'right' : 'left'),
		indent,
		first,
		endInset: visioLineMargin(margins, rtl ? 'left' : 'right') + trailing,
	};
}
