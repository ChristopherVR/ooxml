// Yjs removes a whole subtree when Undo deletes the row or cell that contains it. Its
// paragraph filter alone cannot keep text that someone else added inside that subtree.
import type { Node } from 'prosemirror-model';
import type { Transform } from 'prosemirror-transform';
import * as Y from 'yjs';

function hasPeerText(parent: Y.XmlElement, local: number): boolean {
	for (const child of parent.toArray()) {
		if (child instanceof Y.XmlElement && hasPeerText(child, local)) return true;
		if (
			child instanceof Y.XmlText &&
			Y.getTypeChildren(child).some(
				(item) => !item.deleted && item.countable && item.id.client !== local,
			)
		)
			return true;
	}
	return false;
}

/** Look at the same insertions Undo will remove. Do not pop or mutate the history to preview it. */
export function undoRemovesPeerTableText(manager: Y.UndoManager): boolean {
	const { store, clientID } = manager.doc;
	for (let index = manager.undoStack.length - 1; index >= 0; index--) {
		const { insertions, deletions } = manager.undoStack[index]!;
		let live = false;
		for (const [client, ranges] of insertions.clients) {
			for (const { clock, len } of ranges) {
				let start = clock;
				while (start < clock + len) {
					let item = Y.getItem(store, Y.createID(client, start));
					start = item.id.clock + item.length;
					while (item.redone) item = Y.getItem(store, item.redone);
					if (item.deleted) continue;
					live = true;
					const node = item.content instanceof Y.ContentType && item.content.type;
					if (
						node instanceof Y.XmlElement &&
						['tableCell', 'tableRow', 'table'].includes(node.nodeName) &&
						hasPeerText(node, clientID)
					)
						return true;
				}
			}
		}
		// Yjs skips entries whose insertions have already been removed by somebody else.
		if (live || deletions.clients.size) break;
	}
	return false;
}

// Yjs restores an item immediately before the one it undoes. Follow this
// link across Redo and Undo, without retaining a separate history in the room.
function original(parent: Y.XmlElement, index: number) {
	let item = parent.get(index)?._item;
	while (item?.rightOrigin) {
		const prior = Y.getItem(parent.doc!.store, item.rightOrigin);
		if (!prior.deleted || prior.parent !== item.parent) break;
		item = prior;
	}
	return item;
}

/** Two authors undoing overlapping deletions each restore the shared part.
 * Show it once only if both versions still agree, down to their cell ids,
 * and both came from the same deleted item. Keep divergent edits visible. */
export function hideRestorations(tr: Transform, fragment: Y.XmlFragment) {
	const copies: { at: number; node: Node }[] = [];
	tr.doc.forEach((table, start, block) => {
		if (table.type.name !== 'table') return;
		const copy = (parent: Node, index: number, at: number, row?: number) => {
			if (!index) return false;
			const node = parent.child(index),
				previous = parent.child(index - 1);
			const cell = row === undefined ? node.firstChild : node;
			const before = row === undefined ? previous.firstChild : previous;
			if (
				!cell?.attrs.sourceCellKey ||
				cell.attrs.sourceCellKey !== before?.attrs.sourceCellKey ||
				!node.eq(previous)
			)
				return false;
			const element = fragment.get(block);
			if (!(element instanceof Y.XmlElement) || element.getAttribute('id') !== table.attrs.id)
				return false;
			const owner = row === undefined ? element : element.get(row);
			if (!(owner instanceof Y.XmlElement) || owner.length !== parent.childCount) return false;
			const first = original(owner, index - 1);
			if (!first?.deleted || original(owner, index) !== first) return false;
			copies.push({ at, node });
			return true;
		};
		table.forEach((row, offset, index) => {
			const at = start + offset + 1;
			if (!copy(table, index, at))
				row.forEach((_cell, inside, column) => copy(row, column, at + 1 + inside, index));
		});
	});
	for (const { at, node } of copies.reverse()) tr.delete(at, at + node.nodeSize);
	return copies.length;
}
