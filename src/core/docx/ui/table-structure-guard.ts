import type { Node } from 'prosemirror-model';
import { Plugin } from 'prosemirror-state';
import { subtreeSome } from './subtree-some';
import { REMOTE_TRANSACTION_META } from './track-changes-mode';
/** Enforce the serializer's existing structure boundary before unsupported edits enter history. */
/** Meta on a transaction made by the merge-aware table commands, which may restructure a merged table. */
export const RESTRUCTURE_TABLE_META = 'docx-restructure-table';
/** Meta of an edit that adds rows or columns to a shared table or takes them out: the table's id. */
export const SHARED_TABLE_META = 'docx-shared-table';

/** Whether a node is or holds a table whose structure the editor must keep. */
const hasLockedTable = subtreeSome(
	(node) => node.type.name === 'table' && node.attrs.structureEditable === false,
);

export function tableStructureGuardPlugin(): Plugin {
	const cache = new WeakMap<Node, ReadonlyMap<string, Node>>();
	const tables = (node: Node): ReadonlyMap<string, Node> => {
		const prior = cache.get(node);
		if (prior) return prior;
		const result = new Map<string, Node>();
		if (node.type.name === 'table') result.set(String(node.attrs.id), node);
		else if (!node.isTextblock && !node.isLeaf)
			node.forEach((child) => {
				for (const [id, table] of tables(child)) result.set(id, table);
			});
		cache.set(node, result);
		return result;
	};
	/** Whether two cells hold the same tables; their paragraphs may differ. */
	const sameTables = (before: Node, after: Node): boolean => {
		const others = (cell: Node) => cell.children.filter((child) => !child.isTextblock);
		const now = others(after);
		return (
			others(before).length === now.length &&
			others(before).every(
				(child, index) =>
					child.sameMarkup(now[index]!) &&
					(child.type.name !== 'table' || sameStructure(child, now[index]!)),
			)
		);
	};
	const sameStructure = (before: Node, after: Node): boolean => {
		if (before.childCount !== after.childCount) return false;
		for (let rowIndex = 0; rowIndex < before.childCount; rowIndex++) {
			const row = before.child(rowIndex),
				next = after.child(rowIndex);
			if (row.childCount !== next.childCount) return false;
			for (let cellIndex = 0; cellIndex < row.childCount; cellIndex++) {
				const cell = row.child(cellIndex),
					target = next.child(cellIndex);
				if (cell.type !== target.type) return false;
				for (const attr of ['sourceCellKey', 'colspan', 'rowspan', 'widthTwips'])
					if (cell.attrs[attr] !== target.attrs[attr]) return false;
				// The cells of a table that is built again when it is saved take paragraphs like any others.
				if (before.attrs.restructurable && after.attrs.restructurable) {
					if (!sameTables(cell, target)) return false;
					continue;
				}
				if (cell.childCount !== target.childCount) return false;
				for (let i = 0; i < cell.childCount; i++) {
					const child = cell.child(i),
						other = target.child(i);
					if (child.type !== other.type) return false;
					if (child.type.name === 'paragraph') {
						if (child.attrs.id !== other.attrs.id) return false;
					} else if (child.type.name === 'table') {
						// A nested table keeps its grid and merges; only the text in its cells may change.
						if (!child.sameMarkup(other) || !sameStructure(child, other)) return false;
					} else if (!child.eq(other)) return false;
				}
			}
		}
		return true;
	};
	return new Plugin({
		filterTransaction(transaction, state) {
			if (!transaction.docChanged || transaction.getMeta(RESTRUCTURE_TABLE_META)) return true;
			// A peer's edit passed its own guard: refusing it here would leave the two documents apart.
			if (
				transaction.getMeta('y-sync$') !== undefined ||
				transaction.getMeta(REMOTE_TRANSACTION_META)
			)
				return true;
			// Undo and redo only move between states a structure command (or the source) produced.
			if (transaction.getMeta('history$')) return true;
			if (!hasLockedTable(state.doc)) return true;
			const after = tables(transaction.doc);
			for (const [id, before] of tables(state.doc)) {
				if (before.attrs.structureEditable !== false) continue;
				const target = after.get(id);
				// Deleting a complete source table is supported; changing its internal source slots is not.
				if (
					target &&
					target !== before &&
					(target.attrs.structureEditable !== false || !sameStructure(before, target))
				)
					return false;
			}
			return true;
		},
	});
}
