import type { Transaction } from 'prosemirror-state';

/** The new text is the editor's own, whoever inserted the letters before. */
const REVISIONS = new Set(['insertion', 'deletion']);

/**
 * Puts `value` in the place of the letters from `from` to `to`, with what the first of them had.
 * `insertText` alone drops the marks that take in no typing: a hyperlink, a comment, a field.
 */
export function replaceLetters(
	tr: Transaction,
	from: number,
	to: number,
	value: string,
): Transaction {
	const ends = (tr.doc.nodeAt(from)?.marks ?? []).filter(
		({ type }) => type.spec.inclusive === false && !REVISIONS.has(type.name),
	);
	tr.insertText(value, from, to);
	for (const mark of ends) tr.addMark(from, from + value.length, mark);
	return tr;
}
