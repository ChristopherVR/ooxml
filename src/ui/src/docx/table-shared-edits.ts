// Rows and columns that come and go while others edit the table too: only their own cells are put in
// or taken out, so that whatever a co-author types in the others stays.
import { cellKeyOf, RESTRUCTURE_TABLE_META, SHARED_TABLE_META } from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import { gridOf, widthForGrid } from './table-restructure';

interface TableAt {
	table: ProseMirrorNode;
	tablePos: number;
}

/** The start of row `row`, or of its cell `cell`, in the table as it was before the edit. */
function startOf({ table, tablePos }: TableAt, row: number, cell?: number): number {
	let pos = tablePos + 1;
	for (let index = 0; index < row; index++) pos += table.child(index).nodeSize;
	if (cell === undefined) return pos;
	pos++;
	for (let index = 0; index < cell; index++) pos += table.child(row).child(index).nodeSize;
	return pos;
}

const marked = (tr: Transaction, { table }: TableAt): Transaction =>
	tr.setMeta(RESTRUCTURE_TABLE_META, true).setMeta(SHARED_TABLE_META, String(table.attrs.id));

function setWidths(tr: Transaction, { table, tablePos }: TableAt, grid?: readonly number[]): void {
	if (!grid) return;
	tr.setNodeAttribute(tablePos, 'grid', JSON.stringify(grid));
	for (const [name, value] of Object.entries(widthForGrid(table, grid)))
		tr.setNodeAttribute(tablePos, name, value);
}

// A cell in a new row names its column by the key in an existing row. Edits of
// the column share that key with every peer, including one who never saw the old table.
const sourceRow = (table: ProseMirrorNode) =>
	table.children.findIndex(
		(row) => row.childCount && row.children.every((cell) => !cell.attrs.sharedColumn),
	);
const inColumn = (cell: ProseMirrorNode, source: ProseMirrorNode) =>
	cell.type.create({ ...cell.attrs, sharedColumn: cellKeyOf(source) }, cell.content);

/** Puts the rows that `next` has more than the table, from `row` on, in the table. */
export function insertSharedRows(
	tr: Transaction,
	at: TableAt,
	next: ProseMirrorNode,
	row: number,
	room: boolean,
): Transaction | undefined {
	const added = next.children.slice(row, row + next.childCount - at.table.childCount);
	const index = room ? sourceRow(at.table) : -1;
	const source = index >= 0 ? at.table.child(index) : undefined;
	const rows = added.map((node) =>
		source && node.childCount === source.childCount
			? node.type.create(
					node.attrs,
					node.children.map((cell, i) => inColumn(cell, source.child(i))),
				)
			: node,
	);
	return rows.length ? marked(tr.insert(startOf(at, row), rows), at) : undefined;
}

/** Puts the cells that `next` has and the table lacks in its rows, and says how wide they are. */
export function insertSharedColumns(
	tr: Transaction,
	at: TableAt,
	next: ProseMirrorNode,
): Transaction | undefined {
	if (next.childCount !== at.table.childCount) return undefined;
	const source = sourceRow(at.table);
	const keys = new Set(source < 0 ? [] : at.table.child(source).children.map(cellKeyOf));
	const key = (cell: ProseMirrorNode) => cell.firstChild?.attrs.id as unknown;
	const width = at.table.firstChild?.childCount ?? 0;
	const count = (next.firstChild?.childCount ?? 0) - width;
	for (let row = next.childCount - 1; row >= 0; row--) {
		const held = new Set(at.table.child(row).children.map(key));
		const cells = next.child(row).children;
		const index = cells.findIndex((cell) => !held.has(key(cell)));
		if (index < 0 || count < 1 || cells.length !== held.size + count) return undefined;
		// If the source row was removed, a new key from a different row would
		// make all surviving cells look like deletions.
		const tagged = at.table.child(row).children.some((cell) => keys.has(cell.attrs.sharedColumn));
		tr.insert(
			startOf(at, row, index),
			cells
				.slice(index, index + count)
				.map((cell, i) => (tagged ? inColumn(cell, next.child(source).child(index + i)) : cell)),
		);
	}
	setWidths(tr, at, gridOf(next));
	return marked(tr, at);
}

export function deleteSharedRows(
	tr: Transaction,
	at: TableAt,
	first: number,
	last: number,
): Transaction {
	const source = sourceRow(at.table);
	if (first <= source && source <= last) tr.setMeta('docx-deleted-source-row', at.table.attrs.id);
	return marked(tr.delete(startOf(at, first), startOf(at, last + 1)), at);
}

export function deleteSharedColumns(
	tr: Transaction,
	at: TableAt,
	first: number,
	last: number,
	grid: readonly number[] | undefined,
): Transaction {
	for (let row = at.table.childCount - 1; row >= 0; row--)
		tr.delete(startOf(at, row, first), startOf(at, row, last + 1));
	setWidths(
		tr,
		at,
		grid?.filter((_, index) => index < first || index > last),
	);
	return marked(tr, at);
}
