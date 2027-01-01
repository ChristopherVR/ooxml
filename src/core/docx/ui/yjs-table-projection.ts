// An editor can already see a redundant blank while a co-author is typing into
// it offline. Omit the blank from the view and file. Keep the same node in the
// room so late edits to it can still arrive.
import type { Node } from 'prosemirror-model';
import { Plugin, PluginKey, type EditorState, type Transaction } from 'prosemirror-state';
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

interface Hidden {
	at: number;
	cell: Node;
}
interface Projection {
	hidden: Hidden[];
	full: Transform;
	crossed: boolean;
}
const key = new PluginKey<Projection | null>('word-table-projection');
export const roomBody = (state: EditorState) => key.getState(state)?.full;

/** The binding's relative positions count the hidden cells too. */
export function roomSelection(
	binding: Parameters<typeof getRelativeSelection>[0],
	state: EditorState,
) {
	const full = roomBody(state);
	if (!full) return getRelativeSelection(binding, state);
	const selection = state.selection.map(full.doc, full.mapping);
	return getRelativeSelection(binding, { selection } as EditorState);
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

/** Opening, saving and receiving the room body all start from the complete rows. */
function hideBlanks(tr: Transform) {
	const doc = tr.doc;
	doc.forEach((table, start) => {
		if (table.type.name !== 'table') return;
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
				const at = tr.mapping.map(positions.posAtIndex(index));
				tr.delete(at, at + row.child(index).nodeSize);
			}
		});
	});
}

/** Carry the blanks along through edits. A row taken out loses its blanks too. */
function track(
	tr: Transform,
	prior: Projection | null,
	repair: boolean,
	removed?: string,
): Projection | null {
	if (!tr.docChanged || (!repair && !prior)) return prior;
	let hidden = prior?.hidden ?? [];
	let crossed = false;
	tr.mapping.maps.forEach((map, index) => {
		hidden = hidden.flatMap(({ at, cell }) => {
			const mapped = map.mapResult(at, -1);
			// Deleting two visible columns may span a hidden cell between them.
			// Retain the hidden cell unless the row itself was removed.
			if (mapped.deletedAcross && map.mapResult(tr.docs[index]!.resolve(at).before()).deletedAfter)
				return [];
			if (mapped.deletedAcross) crossed = true;
			return [{ at: mapped.pos, cell }];
		});
		if (repair)
			map.forEach((from, to, start, end) => {
				const cell = tr.docs[index]!.nodeAt(from);
				if (
					start === end &&
					cell?.type.name === 'tableCell' &&
					cell.attrs.sharedColumn &&
					cell.nodeSize === to - from
				)
					hidden.push({ at: start, cell });
			});
	});
	if (!hidden.length) return null;
	const full = new Transform(tr.doc);
	for (const entry of hidden.sort((a, b) => b.at - a.at)) {
		const { at, cell } = entry;
		if (removed && tr.doc.resolve(at).node(-1).attrs.id === removed)
			entry.cell = cell.type.create({ ...cell.attrs, sharedOmitted: true }, cell.content);
		full.insert(at, entry.cell);
	}
	return { hidden, full, crossed };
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
	for (const { at, cell } of projection.hidden) {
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
export function projectRoomTables(doc: Node) {
	const initial = new Transform(doc);
	hideBlanks(initial);
	return {
		doc: initial.doc,
		plugin: new Plugin({
			key,
			state: {
				init: () => track(initial, null, true),
				apply: (tr, prior) =>
					incoming(tr)
						? null
						: track(
								tr,
								prior,
								tr.getMeta(RESTRUCTURE_TABLE_META) && tr.getMeta(UNRECORDED_META),
								tr.getMeta('docx-deleted-source-row'),
							),
			},
			// Project incoming changes even for a read-only participant.
			appendTransaction: (transactions, _before, state) => {
				if (!transactions.some(incoming)) return;
				const tr = state.tr;
				hideBlanks(tr);
				if (tr.docChanged)
					return tr
						.setMeta(RESTRUCTURE_TABLE_META, true)
						.setMeta(UNRECORDED_META, true)
						.setMeta('dve-remote', true)
						.setMeta('addToHistory', false);
			},
		}),
	};
}
