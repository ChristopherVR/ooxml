// Delete at the end of a paragraph before a table: Word 16 moves the paragraph's text in front of
// the text of the first cell, whose paragraph keeps its own formatting (`table-join-text.test.ts`).
import { sectionLayoutOf, UNTRACKABLE_META } from 'ooxml-core/docx/ui';
import type { Node } from 'prosemirror-model';
import { TextSelection, type EditorState, type Transaction } from 'prosemirror-state';
import { StepMap } from 'prosemirror-transform';
import { MOVED_TEXT_META } from './bookmark-anchors';

/** Whether a section ends with the paragraph, whose break a table cell cannot hold. */
export const endsSection = (doc: Node, { attrs }: Node): boolean =>
	sectionLayoutOf(doc)
		.slice(0, -1)
		.some(({ endsAtBlockId }) => endsAtBlockId === attrs.id);

/**
 * Moves the text of the paragraph with the cursor into the first cell of the table after it, or of
 * the table that this cell starts with. Undefined where the cell starts with something else. The
 * steps leave the table's own tokens alone, so that a row or column that somebody else adds there
 * at the same time stays, and the bookmarks are told where the text went. Word does nothing here
 * while it tracks changes, and the tracked version of this edit is refused.
 */
export function joinIntoTable({ doc, selection, tr }: EditorState): Transaction | undefined {
	const { $head } = selection;
	const [from, tablePos] = [$head.before(), $head.after()];
	// What opens before the text of the cell: table, row, cell, perhaps again, paragraph.
	let depth = 1;
	let node = doc.nodeAt(tablePos);
	for (; node && !node.isTextblock && /^table/.test(node.type.name); node = node.firstChild)
		depth++;
	if (!node?.isTextblock || !node.inlineContent) return undefined;
	tr.insert(tablePos + depth, $head.parent.content).delete(from, tablePos);
	return tr
		.setSelection(TextSelection.create(tr.doc, from + depth + $head.parent.content.size))
		.setMeta(MOVED_TEXT_META, new StepMap([from, 1, depth, tablePos - 1, 1 + depth, 0]))
		.setMeta(UNTRACKABLE_META, true)
		.scrollIntoView();
}
