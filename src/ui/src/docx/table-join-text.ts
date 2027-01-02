// Delete at the end of a paragraph before a table: Word 16 moves the paragraph's text in front of
// the text of the first cell, whose paragraph keeps its own formatting (`table-join-text.test.ts`).
import { sectionLayoutOf, UNTRACKABLE_META } from 'ooxml-core/docx/ui';
import { Fragment, Slice, type Node } from 'prosemirror-model';
import { TextSelection, type EditorState, type Transaction } from 'prosemirror-state';
import { ReplaceAroundStep } from 'prosemirror-transform';

/** Whether a section ends with the paragraph, whose break a table cell cannot hold. */
export const endsSection = (doc: Node, { attrs }: Node): boolean =>
	sectionLayoutOf(doc)
		.slice(0, -1)
		.some(({ endsAtBlockId }) => endsAtBlockId === attrs.id);

/**
 * Moves the text of the paragraph with the cursor into the first cell of the table after it, or of
 * the table that this cell starts with. Undefined where the cell starts with something else. The
 * text is moved, not written again, so that bookmarks and comments in it stay. Word does nothing
 * here while it tracks changes, and the tracked version of this edit is refused.
 */
export function joinIntoTable({ doc, selection, tr }: EditorState): Transaction | undefined {
	const { $head } = selection;
	const [from, tablePos] = [$head.before(), $head.after()];
	// The nodes that open before the text of the cell: table, row, cell, perhaps again, paragraph.
	const opened: Node[] = [];
	let node = doc.nodeAt(tablePos);
	while (node && !node.isTextblock && /^table/.test(node.type.name)) {
		opened.push(node);
		node = node.firstChild;
	}
	if (!node?.isTextblock || !node.inlineContent) return undefined;
	const depth = opened.length + 1;
	const shells = opened.reduceRight(
		(content, shell) => Fragment.from(shell.copy(content)),
		Fragment.from(node.copy(Fragment.empty)),
	);
	tr.step(
		new ReplaceAroundStep(
			from,
			tablePos + depth,
			from + 1,
			tablePos - 1,
			new Slice(shells, 0, depth),
			depth,
		),
	);
	return tr
		.setSelection(TextSelection.create(tr.doc, from + depth + $head.parent.content.size))
		.setMeta(UNTRACKABLE_META, true)
		.scrollIntoView();
}
