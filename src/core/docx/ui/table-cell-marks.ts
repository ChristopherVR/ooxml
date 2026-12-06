// Tracked cell insertions, deletions and merges in the editor: each marked cell is a review range,
// resolved by the host (which removes, keeps or unmerges the cell in its model and redraws the table).
import type { Node } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import type { Revision } from '../model';

/** The cell revision a table cell node shows (`w:cellIns`, `w:cellDel`, `w:cellMerge`). */
export const cellMarkOf = (node: Node): Revision | undefined =>
	node.type.name === 'tableCell'
		? ((node.attrs.cellRevision as Revision | null) ?? undefined)
		: undefined;

export interface CellMarkRange {
	id: string;
	author: string;
	from: number;
	to: number;
	/** The table holding the cell. */
	tablePos: number;
}

/** The marked cells of `doc`, in document order. */
export function cellMarkRanges(doc: Node): CellMarkRange[] {
	const ranges: CellMarkRange[] = [];
	const tables: number[] = [];
	doc.descendants((node, pos) => {
		if (node.type.name === 'table') tables.push(pos);
		const mark = cellMarkOf(node);
		if (mark) {
			const tablePos = tables.filter((at) => at < pos).at(-1) ?? 0;
			ranges.push({
				id: mark.id,
				author: mark.author,
				from: pos + 1,
				to: pos + node.nodeSize - 1,
				tablePos,
			});
		}
		return node.type.name !== 'paragraph';
	});
	return ranges;
}

/** Resolves the cell revision `id` of the table `table` at `pos` (registered by the host). */
export type CellMarkResolver = (
	tr: Transaction,
	pos: number,
	table: Node,
	id: string,
	mode: 'accept' | 'reject',
) => void;

const resolvers = new WeakMap<object, CellMarkResolver>();
export const setCellMarkResolver = (view: object, resolver: CellMarkResolver) =>
	resolvers.set(view, resolver);

/** Resolves `ranges` last and from the end, as each redraws its table. */
export function resolveCellMarks(
	view: object,
	tr: Transaction,
	ranges: readonly { id: string; tablePos?: number }[],
	mode: 'accept' | 'reject',
): void {
	const resolver = resolvers.get(view);
	if (!resolver) return;
	for (const range of [...ranges].sort((a, b) => (b.tablePos ?? 0) - (a.tablePos ?? 0))) {
		const pos = tr.mapping.map(range.tablePos ?? 0, -1);
		const table = tr.doc.nodeAt(pos);
		if (table?.type.name === 'table') resolver(tr, pos, table, range.id, mode);
	}
}
