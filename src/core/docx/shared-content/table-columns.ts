// Cells in a row added in a Yjs room refer to the corresponding cells of a source row.
// The references travel in the room only.
import type { Node } from 'prosemirror-model';
import { cellKeyOf } from '../ui/table-slots';

/** Cells in the same column share this local identity and its last known grid width. */
export interface Column {
	width?: number;
}

/** One change of a row: insert a cell like `like` before `index` or remove the cell there. */
export type Change = { index: number; like?: Node; column?: Column };

export const isEmpty = (cell: Node) =>
	cell.childCount === 1 &&
	cell.firstChild!.type.name === 'paragraph' &&
	!cell.firstChild!.childCount &&
	!cell.firstChild!.attrs.contentControl &&
	!cell.firstChild!.attrs.bookmarks?.length &&
	!cell.firstChild!.attrs.bookmarkAnchors &&
	!cell.firstChild!.attrs.permissions &&
	!cell.attrs.contentControl;

export const plain = (row: Node) => {
	const props = row.attrs.properties as { gridBefore?: number; gridAfter?: number } | null;
	return (
		row.childCount > 0 &&
		!props?.gridBefore &&
		!props?.gridAfter &&
		row.children.every((cell) => cell.attrs.colspan === 1 && cell.attrs.rowspan === 1)
	);
};

/** Ignore existing short rows and tables with merged cells or gaps. */
export function columnSource(table: Node) {
	const rows = table.children.filter((row) => !row.firstChild?.attrs.sharedColumn);
	if (
		rows.length < table.childCount &&
		table.attrs.structureEditable !== false &&
		table.children.every(plain) &&
		rows.every((row) => row.childCount === rows[0]!.childCount)
	)
		return rows[0];
}

/** Two peers that fill a gap independently see the same cell order on sync.
 * Keep the occupied cell, then the first. Only empty cells can be removed. */
export function columnChanges(row: Node, source: Node): Change[] {
	const keys = source.children.map(cellKeyOf);
	const names = row.children.map((cell) => cell.attrs.sharedColumn as string);
	const wanted = new Set(keys);
	if (
		!names.every(Boolean) ||
		!names.some((name) => wanted.has(name)) ||
		wanted.size !== keys.length ||
		wanted.has('')
	)
		return [];
	const held = new Map<string, number>();
	const changes: Change[] = [];
	for (const [index, name] of names.entries()) {
		const other = held.get(name);
		if (!wanted.has(name) || other !== undefined) {
			if (isEmpty(row.child(index))) {
				changes.push({ index });
				continue;
			}
			if (other !== undefined && isEmpty(row.child(other))) changes.push({ index: other });
		}
		held.set(name, index);
	}
	let at = row.childCount;
	for (let i = keys.length - 1; i >= 0; i--) {
		const index = held.get(keys[i]!);
		if (index === undefined) changes.push({ index: at, like: source.child(i) });
		// Occupied repairs of several adjacent columns can interleave. Do not
		// collapse them into a normal-looking row with text under the wrong headings.
		else if (index > at) return [];
		else at = index;
	}
	return changes.reverse();
}
