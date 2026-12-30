// Yjs removes a whole subtree when Undo deletes the row or cell that contains it. Its
// paragraph filter alone cannot keep text that someone else added inside that subtree.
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
