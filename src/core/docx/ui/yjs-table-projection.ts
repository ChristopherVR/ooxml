// Omit redundant blanks and tables emptied by concurrent row or column
// deletions from the view and file. Keep their nodes in the room so late
// typing and either author's undo can still reach them.
import type { Node } from 'prosemirror-model';
import {
	Plugin,
	PluginKey,
	Selection,
	type EditorState,
	type Transaction,
} from 'prosemirror-state';
import { Transform } from 'prosemirror-transform';
import * as Y from 'yjs';
import { getRelativeSelection, ySyncPluginKey } from 'y-prosemirror';
import {
	columnChanges,
	columnSource,
	isEmpty,
	plain,
	type Change,
} from '../shared-content/table-columns';
import { RESTRUCTURE_TABLE_META } from './table-structure-guard';
import { cellKeyOf } from './table-slots';
import { UNRECORDED_META } from './unrecorded-meta';
import { hideRestorations, type Mirror } from './yjs-table-undo';

interface Hidden {
	at: number;
	node: Node;
	copy?: Mirror;
}
interface Projection {
	hidden: Hidden[];
	full: Transform;
	crossed: boolean;
	placeholder: Node | undefined;
}
const key = new PluginKey<Projection | null>('word-table-projection');
export const roomBody = (state: EditorState) => key.getState(state)?.full;

/** Both the binding and presence count the hidden cells and tables too. */
export function roomCursor(state: EditorState) {
	const projection = key.getState(state);
	if (!projection) return state.selection;
	// Mapping the caret into a body with no textblock selects the entire
	// document. Keep a cursor at the start for when the first row returns.
	if (projection.placeholder && state.selection.empty)
		return { anchor: 0, head: 0, jsonID: 'text' };
	const { full } = projection;
	return state.selection.map(full.doc, full.mapping);
}

export function roomSelection(
	binding: Parameters<typeof getRelativeSelection>[0],
	state: EditorState,
) {
	const selection = roomCursor(state);
	return getRelativeSelection(
		binding,
		selection === state.selection ? state : ({ selection } as EditorState),
	);
}

/** With no source, only hide blanks already omitted when it was removed.
 * If a late edit fills a duplicate, keep that cell instead of its empty twin. */
function priorBlanks(row: Node): Change[] {
	const changes: Change[] = [];
	row.forEach((cell, _offset, index) => {
		if (!cell.attrs.sharedOmitted || !cell.attrs.sharedColumn) return;
		if (isEmpty(cell)) changes.push({ index });
		else {
			const other = row.children.findIndex(
				(item) =>
					item.attrs.sharedColumn === cell.attrs.sharedColumn &&
					!item.attrs.sharedOmitted &&
					isEmpty(item),
			);
			if (other >= 0 && !changes.some((change) => change.index === other))
				changes.push({ index: other });
		}
	});
	return changes;
}

const emptyTable = (node: Node) =>
	node.type.name === 'table' && node.children.every((row) => !row.childCount);

/** Opening, saving and receiving the room body all start from the complete rows. */
function project(tr: Transform, fragment?: Y.XmlFragment) {
	const copies = fragment ? hideRestorations(tr, fragment) : [];
	const doc = tr.doc;
	const emptyTables: Hidden[] = [];
	doc.forEach((table, start) => {
		if (table.type.name !== 'table') return;
		if (emptyTable(table)) {
			emptyTables.push({ at: start, node: table });
			return;
		}
		const source = columnSource(table);
		const names = new Set(source?.children.map(cellKeyOf));
		table.forEach((row, offset) => {
			if (!row.children.some((cell) => cell.attrs.sharedColumn) || !plain(row)) return;
			const changes =
				source && row.children.some((cell) => names.has(cell.attrs.sharedColumn))
					? columnChanges(row, source)
					: priorBlanks(row);
			if (!changes.length) return;
			const positions = doc.resolve(start + offset + 2);
			// Work backwards so adjacent blanks keep their order when restored.
			for (const { index, like } of changes.sort((a, b) => b.index - a.index)) {
				if (like) continue;
				const at = tr.mapping.slice(copies.length).map(positions.posAtIndex(index));
				tr.delete(at, at + row.child(index).nodeSize);
			}
		});
	});
	// Adjacent tables can occupy the same gap. Restore the rightmost one first.
	for (const { at, node } of emptyTables.reverse()) {
		const start = tr.mapping.slice(copies.length).map(at);
		tr.delete(start, start + node.nodeSize);
	}
	return copies;
}

/** Carry the blanks along through edits. A row taken out loses its blanks too. */
function track(
	tr: Transform,
	prior: Projection | null,
	repair: boolean,
	removed?: string,
	copies: readonly Mirror[] = [],
): Projection | null {
	if (!tr.docChanged || (!repair && !prior)) return prior;
	let hidden = prior?.hidden ?? [];
	let placeholder = prior?.placeholder;
	let crossed = false;
	tr.mapping.maps.forEach((map, index) => {
		hidden = hidden.flatMap<Hidden>(({ at, node, copy }) => {
			const mapped = map.mapResult(at, -1);
			if (copy) {
				const visible = map.mapResult(copy.at);
				return visible.deletedAfter
					? []
					: [{ at: mapped.pos, node, copy: { at: visible.pos, node: copy.node } }];
			}
			// An edit across the entire gap also removes the empty table.
			if (node.type.name === 'table') return mapped.deletedAcross ? [] : [{ at: mapped.pos, node }];
			// Deleting two visible columns may span a hidden cell between them.
			// Retain the hidden cell unless the row itself was removed.
			if (mapped.deletedAcross && map.mapResult(tr.docs[index]!.resolve(at).before()).deletedAfter)
				return [];
			if (mapped.deletedAcross) crossed = true;
			return [{ at: mapped.pos, node }];
		});
		if (repair)
			map.forEach((from, to, start, end) => {
				const node = tr.docs[index]!.nodeAt(from);
				if (!node || node.nodeSize !== to - from) return;
				if (copies[index]) hidden.push({ at: start, node, copy: copies[index] });
				else if (emptyTable(node)) {
					// Removing the very last block makes ProseMirror supply a paragraph
					// for the caret. Leave it out of the room until somebody edits it.
					if (start !== end) placeholder = (tr.docs[index + 1] ?? tr.doc).firstChild ?? undefined;
					hidden.push({ at: start, node });
				} else if (start === end && node.type.name === 'tableCell' && node.attrs.sharedColumn)
					hidden.push({ at: start, node });
			});
	});
	if (!hidden.length) return null;
	const full = new Transform(tr.doc);
	for (const entry of hidden.sort((a, b) => b.at - a.at)) {
		if (entry.copy) continue;
		const { at, node } = entry;
		if (
			removed &&
			node.type.name === 'tableCell' &&
			tr.doc.resolve(at).node(-1).attrs.id === removed
		)
			entry.node = node.type.create({ ...node.attrs, sharedOmitted: true }, node.content);
		full.insert(at, entry.node);
	}
	// Apply subsequent edits to both restorations. Redo can remove either
	// copy, and deleting the visible one takes its twin out too.
	for (const entry of hidden) {
		if (!entry.copy) continue;
		const at = full.mapping.map(entry.at, -1);
		const visible = full.doc.nodeAt(full.mapping.map(entry.copy.at));
		// Keep the binding's exact node for unchanged copies. Replacing an
		// empty paragraph can create a spurious edit and clear Redo.
		if (visible?.type === entry.node.type)
			full.insert(at, visible.eq(entry.copy.node) ? entry.node : visible);
	}
	if (placeholder && tr.doc.childCount === 1 && tr.doc.firstChild === placeholder) {
		// Several adjacent empty tables can put the placeholder between them.
		const at = full.mapping.map(0);
		full.delete(at, at + placeholder.nodeSize);
	} else placeholder = undefined;
	return { hidden, full, crossed, placeholder };
}

/** A visible range deletion can be two disjoint deletions in the room.
 * Delete the exact cells before the binding pairs cells by position, which
 * could otherwise replace the hidden one and discard a co-author's typing. */
export function deleteAcrossBlanks(
	state: EditorState,
	fragment: Y.XmlFragment,
	mapping: Pick<Map<object, unknown>, 'delete'>,
) {
	const projection = key.getState(state);
	if (!projection?.crossed) return;
	const { full } = projection;
	for (const { at, node: cell, copy } of projection.hidden) {
		if (copy || cell.type.name !== 'tableCell') continue;
		const pos = full.doc.resolve(full.mapping.map(at, -1));
		const table = fragment.get(pos.index(0));
		if (
			!(table instanceof Y.XmlElement) ||
			table.nodeName !== 'table' ||
			table.getAttribute('id') !== pos.node(-1).attrs.id
		)
			continue;
		const row = table.get(pos.index(-1));
		if (
			!(row instanceof Y.XmlElement) ||
			row.nodeName !== 'tableRow' ||
			row.length <= pos.parent.childCount
		)
			continue;
		const cells = row.toArray();
		const keys = cells.map((item) =>
			item instanceof Y.XmlElement ? (item.getAttribute('sourceCellKey') ?? '') : '',
		);
		const keep = pos.parent.children.map(cellKeyOf);
		const remaining = new Set(keep);
		const retained = keys.filter((name) => remaining.has(name));
		if (
			!keys.includes(cellKeyOf(cell)) ||
			!keys.every(Boolean) ||
			new Set(keys).size !== cells.length ||
			!keep.every((name, index) => retained[index] === name)
		)
			continue;
		for (let i = cells.length - 1; i >= 0; i--) {
			if (remaining.has(keys[i]!)) continue;
			mapping.delete(cells[i]!);
			row.delete(i, 1);
		}
	}
}

const incoming = (tr: Transaction) => tr.docChanged && tr.getMeta(ySyncPluginKey)?.isChangeOrigin;
export function projectRoomTables(doc: Node, fragment?: Y.XmlFragment) {
	const initial = new Transform(doc);
	const copies = project(initial, fragment);
	return {
		doc: initial.doc,
		plugin: new Plugin({
			key,
			state: {
				init: () => track(initial, null, true, undefined, copies),
				apply: (tr, prior) =>
					incoming(tr)
						? null
						: track(
								tr,
								prior,
								tr.getMeta(RESTRUCTURE_TABLE_META) && tr.getMeta(UNRECORDED_META),
								tr.getMeta('docx-deleted-source-row'),
								tr.getMeta(key),
							),
			},
			// Project incoming changes even for a read-only participant.
			appendTransaction: (transactions, _before, state) => {
				if (!transactions.some(incoming)) return;
				const tr = state.tr;
				const copies = project(tr, fragment);
				if (tr.docChanged && state.doc.children.every(emptyTable))
					tr.setSelection(Selection.atStart(tr.doc));
				if (tr.docChanged)
					return tr
						.setMeta(key, copies)
						.setMeta(RESTRUCTURE_TABLE_META, true)
						.setMeta(UNRECORDED_META, true)
						.setMeta('dve-remote', true)
						.setMeta('addToHistory', false);
			},
		}),
	};
}
