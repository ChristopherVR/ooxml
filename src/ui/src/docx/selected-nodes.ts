// What a command on the selection reaches. `selection.from` and `selection.to` name only the first
// of several ranges (every match of a search, the cells of a column), so commands go through these.
import type { Node } from 'prosemirror-model';
import type { EditorState } from 'prosemirror-state';

/** Calls `visit` for every node each selected range touches, with that range. */
export function forSelectedNodes(
	state: EditorState,
	visit: (
		node: Node,
		pos: number,
		range: { from: number; to: number },
		parent: Node | null,
	) => void,
): void {
	for (const { $from, $to } of state.selection.ranges) {
		const range = { from: $from.pos, to: $to.pos };
		state.doc.nodesBetween(range.from, range.to, (node, pos, parent) =>
			visit(node, pos, range, parent),
		);
	}
}

/** Where the selected paragraphs start, each once; else the caret's own. */
export function selectedParagraphs(state: EditorState): number[] {
	const positions = new Set<number>();
	forSelectedNodes(state, (node, pos) => {
		if (node.type.name === 'paragraph') positions.add(pos);
	});
	const { $from } = state.selection;
	if (!positions.size && $from.parent.type.name === 'paragraph') positions.add($from.before());
	return [...positions];
}
