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

interface Restored {
	node: Node;
	at: number;
	index: number;
}

/** Yjs restores an item immediately before the one it undoes. Follow this
 * link across Redo and Undo. New siblings can separate two restorations. */
function restored(parent: Node, element: Y.XmlElement, start: number) {
	const groups = new Map<Y.Item, Restored[]>();
	if (element.length !== parent.childCount) return groups.values();
	const children = element.toArray();
	parent.forEach((node, offset, index) => {
		const current = children[index]?._item;
		let item = current;
		while (item?.rightOrigin) {
			const prior = Y.getItem(element.doc!.store, item.rightOrigin);
			if (!prior.deleted || prior.parent !== item.parent) break;
			item = prior;
		}
		if (!item?.deleted) return;
		let group = groups.get(item);
		if (!group) groups.set(item, (group = []));
		const copy = { node, at: start + offset, index };
		// A new sibling inserted before this copy must stay to its left,
		// even if a peer's restoration precedes them both in the room.
		const previous = children[index - 1]?._item;
		if (previous && current && Y.compareIDs(previous.rightOrigin, current.id)) group.unshift(copy);
		else group.push(copy);
	});
	return groups.values();
}

/** One editor can have inserted a column into a restored row. Show the
 * wider version only if it includes every original cell and its contents. */
function includesRow(row: Node, other: Node) {
	if (!other.childCount || !row.sameMarkup(other)) return false;
	let index = 0;
	for (const cell of row.children) {
		if (!cell.attrs.sourceCellKey) return false;
		if (index < other.childCount && cell.eq(other.child(index))) index++;
	}
	return index === other.childCount;
}

export interface Mirror {
	at: number;
	node: Node;
}

/** Show an unchanged restoration once. For a column with divergent edits
 * keep both versions throughout the table, including in unedited rows. */
export function hideRestorations(tr: Transform, fragment: Y.XmlFragment): Mirror[] {
	const copies: { remove: Restored; keep: Restored }[] = [];
	tr.doc.forEach((table, start, block) => {
		if (table.type.name !== 'table') return;
		const element = fragment.get(block);
		if (!(element instanceof Y.XmlElement) || element.getAttribute('id') !== table.attrs.id) return;
		const hidden = new Set<number>();
		for (const group of restored(table, element, start + 1)) {
			if (group.length < 2) continue;
			const keep = group.reduce((a, b) => (a.node.childCount >= b.node.childCount ? a : b));
			for (const remove of group) {
				if (remove === keep || !includesRow(keep.node, remove.node)) continue;
				hidden.add(remove.index);
				copies.push({ remove, keep });
			}
		}
		const columns = new Map<number, typeof copies>();
		const rows = element.toArray();
		table.forEach((row, offset, index) => {
			const owner = rows[index];
			if (hidden.has(index) || !(owner instanceof Y.XmlElement)) return;
			for (const [keep, ...others] of restored(row, owner, start + offset + 2)) {
				if (!keep?.node.attrs.sourceCellKey) continue;
				for (const remove of others) {
					if (keep.node.attrs.sourceCellKey !== remove.node.attrs.sourceCellKey) continue;
					let cells = columns.get(remove.index);
					if (!cells) columns.set(remove.index, (cells = []));
					cells.push({ remove, keep });
				}
			}
		});
		for (const cells of columns.values())
			if (cells.every(({ keep, remove }) => keep.node.eq(remove.node))) copies.push(...cells);
	});
	const mirrors: Mirror[] = [];
	for (const { remove, keep } of copies.sort((a, b) => b.remove.at - a.remove.at)) {
		tr.delete(remove.at, remove.at + remove.node.nodeSize);
		mirrors.push({ at: tr.mapping.map(keep.at), node: keep.node });
	}
	return mirrors;
}
