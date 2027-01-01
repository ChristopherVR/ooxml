// An editor can already see a redundant blank while a co-author is typing into
// it offline. Omit the blank from the view and file. Keep the same node in the
// room so late edits to it can still arrive.
import type { Node } from 'prosemirror-model';
import { Plugin, PluginKey, type EditorState, type Transaction } from 'prosemirror-state';
import { Transform } from 'prosemirror-transform';
import { getRelativeSelection, ySyncPluginKey } from 'y-prosemirror';
import { columnChanges, columnSource } from '../shared-content/table-columns';
import { RESTRUCTURE_TABLE_META } from './table-structure-guard';
import { UNRECORDED_META } from './unrecorded-meta';

interface Hidden {
	at: number;
	cell: Node;
}
interface Projection {
	hidden: Hidden[];
	full: Transform;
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

/** Opening, saving and receiving the room body all start from the complete rows. */
function hideBlanks(tr: Transform) {
	const doc = tr.doc;
	doc.forEach((table, start) => {
		if (table.type.name !== 'table') return;
		const source = columnSource(table);
		if (!source) return;
		table.forEach((row, offset) => {
			if (!row.firstChild?.attrs.sharedColumn) return;
			const positions = doc.resolve(start + offset + 2);
			// Work backwards so adjacent blanks keep their order when restored.
			for (const { index, like } of columnChanges(row, source).sort((a, b) => b.index - a.index)) {
				if (like) continue;
				const at = tr.mapping.map(positions.posAtIndex(index));
				tr.delete(at, at + row.child(index).nodeSize);
			}
		});
	});
}

/** Carry the blanks along through edits. A row taken out loses its blanks too. */
function track(tr: Transform, prior: Projection | null, repair: boolean): Projection | null {
	if (!tr.docChanged || (!repair && !prior)) return prior;
	let hidden = prior?.hidden ?? [];
	tr.mapping.maps.forEach((map, index) => {
		hidden = hidden.flatMap(({ at, cell }) => {
			const mapped = map.mapResult(at, -1);
			return mapped.deletedAcross ? [] : [{ at: mapped.pos, cell }];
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
	for (const { at, cell } of hidden.sort((a, b) => b.at - a.at)) full.insert(at, cell);
	return { hidden, full };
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
						: track(tr, prior, tr.getMeta(RESTRUCTURE_TABLE_META) && tr.getMeta(UNRECORDED_META)),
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
