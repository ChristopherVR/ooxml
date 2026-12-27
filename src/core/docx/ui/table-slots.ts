// Where the cells of a table in the editor are. It holds one node per visible cell (a vertical merge
// is one node with a rowspan); the cells it continues through are only named, in `continueKeys`.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';

/** One position of a row: a cell node, or a cell the vertical merge above it continues through. */
export interface Slot {
	row: number;
	col: number;
	span: number;
	/** The cell node (the merge start, for a continuation). */
	cell: ProseMirrorNode;
	/** 0 for the cell itself, k for its k-th continuation row. */
	offset: number;
	/** First paragraph id of the source cell this slot stands for. */
	key: string;
}

export const keysOf = (cell: ProseMirrorNode): string[] => {
	try {
		const parsed: unknown = JSON.parse(String(cell.attrs.continueKeys ?? '[]'));
		return Array.isArray(parsed) ? parsed.map(String) : [];
	} catch {
		return [];
	}
};

/** What names a cell in the model: the id of its first paragraph, also in a cell pasted since. */
export const cellKeyOf = (cell: ProseMirrorNode): string =>
	String(
		cell.attrs.sourceCellKey ||
			cell.children.find(({ type }) => type.name === 'paragraph')?.attrs.id ||
			'',
	);

/** The slots of each row of a table node, left to right. */
export function slotsOf(table: ProseMirrorNode): Slot[][] {
	const pending = new Map<number, Slot[]>();
	const rows: Slot[][] = [];
	table.forEach((row, _offset, r) => {
		const carried = [...(pending.get(r) ?? [])].sort((a, b) => a.col - b.col);
		const slots: Slot[] = [];
		const cells: ProseMirrorNode[] = [];
		row.forEach((cell) => cells.push(cell));
		// A row may leave grid columns empty before its first cell (`w:gridBefore`).
		let col = Number((row.attrs.properties as { gridBefore?: number } | null)?.gridBefore) || 0;
		let next = 0;
		while (carried.length || next < cells.length) {
			const continued = carried[0];
			if (continued && continued.col === col) {
				slots.push(continued);
				col += continued.span;
				carried.shift();
				continue;
			}
			const cell = cells[next++];
			if (!cell) break;
			const span = Number(cell.attrs.colspan) || 1;
			const key = cellKeyOf(cell);
			slots.push({ row: r, col, span, cell, offset: 0, key });
			// No further than the table goes, whatever a co-author's editor says.
			const rowspan = Math.min(Number(cell.attrs.rowspan) || 1, table.childCount - r);
			const names = keysOf(cell);
			for (let k = 1; k < rowspan; k++)
				pending.set(r + k, [
					...(pending.get(r + k) ?? []),
					{ row: r + k, col, span, cell, offset: k, key: names[k - 1] ?? `${key}~${k}` },
				]);
			col += span;
		}
		rows.push(slots);
	});
	return rows;
}

/**
 * Takes the row at `rowPos` out of its table, as Delete Rows does: a merge that runs through the row
 * gets shorter, and what is left of one that starts in it is an empty cell of the next row.
 */
export function removeTableRow(tr: Transaction, rowPos: number): void {
	const $row = tr.doc.resolve(rowPos);
	const [table, index] = [$row.parent, $row.index()];
	const end = rowPos + table.child(index).nodeSize;
	const slots = slotsOf(table);
	for (const { cell, col, offset } of [...slots[index]!].reverse()) {
		const rowspan = Number(cell.attrs.rowspan) || 1;
		if (offset || rowspan < 2 || end >= $row.end()) continue;
		const [id = '', ...keys] = keysOf(cell);
		const at = slots[index + 1]!.filter((slot) => !slot.offset && slot.col < col).length;
		const attrs = { ...cell.attrs, ...spanning(rowspan - 1, keys) };
		const paragraph = cell.type.schema.nodes.paragraph!.create({ id });
		tr.insert(
			tr.doc.resolve(end + 1).posAtIndex(at),
			cell.type.create({ ...attrs, sourceCellKey: id, contentControl: null }, paragraph),
		);
	}
	tr.delete(rowPos, end);
	for (const { cell, offset } of slots[index]!) {
		if (!offset) continue;
		const above = index - offset;
		const start = tr.doc.resolve($row.start()).posAtIndex(above);
		const pos = tr.doc.resolve(start + 1).posAtIndex(table.child(above).children.indexOf(cell));
		const rest = spanning(Number(cell.attrs.rowspan) - 1, without(keysOf(cell), offset - 1));
		for (const [name, value] of Object.entries(rest)) tr.setNodeAttribute(pos, name, value);
	}
}

const spanning = (rowspan: number, keys: readonly string[]) => ({
	rowspan,
	continueKeys: keys.length ? JSON.stringify(keys) : null,
});
const without = (keys: readonly string[], at: number) => keys.filter((_, index) => index !== at);
