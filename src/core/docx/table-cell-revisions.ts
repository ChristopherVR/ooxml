// Tracked cell insertions, deletions and merges (ECMA-376 17.13.5.4-6: `w:tcPr/w:cellIns`,
// `w:cellDel` and `w:cellMerge`), read, listed and resolved.
import { first, getW, type XmlElement } from './xml';
import type { Block, DocumentModel, Revision, Table, TableCell } from './model';
import { documentRevisionBlockLists } from './document-paragraphs';
import { dateOf } from './parse-revisions';

export type CellRevisionKind = 'cellInsert' | 'cellDelete' | 'cellMerge';
const CELL_MARKS: Record<string, CellRevisionKind> = {
	cellIns: 'cellInsert',
	cellDel: 'cellDelete',
	cellMerge: 'cellMerge',
};
export const CELL_MARK_NAMES = Object.keys(CELL_MARKS);

/** ST_AnnotationVMerge: `rest` starts a vertical merge, `cont` continues one. */
const MERGE: Record<string, 'restart' | 'continue'> = { rest: 'restart', cont: 'continue' };

export const isCellRevisionKind = (kind: string): kind is CellRevisionKind =>
	kind === 'cellInsert' || kind === 'cellDelete' || kind === 'cellMerge';

/** The cell's tracked insertion, deletion or merge in its `w:tcPr`. */
export function parseCellRevision(props: XmlElement | undefined): Revision | undefined {
	for (const [name, kind] of Object.entries(CELL_MARKS)) {
		const mark = first(props, name);
		if (!mark) continue;
		const date = dateOf(mark);
		const original = MERGE[getW(mark, 'vMergeOrig') ?? ''];
		return {
			id: getW(mark, 'id') ?? '',
			kind,
			author: getW(mark, 'author') ?? '',
			...(date ? { date } : {}),
			...(kind === 'cellMerge' && {
				previousProperties: { verticalMerge: original ?? null },
			}),
		};
	}
	return undefined;
}

/** Word's name for a cell revision (`Revision.Type` 16-18). */
export const CELL_REVISION_TEXT: Record<CellRevisionKind, string> = {
	cellInsert: 'Inserted Cells',
	cellDelete: 'Deleted Cells',
	cellMerge: 'Merged Cells',
};

/** The cell revisions of a story's tables, by the first paragraph of their cell. */
export function cellRevisionEntries(
	blocks: readonly Block[],
): Map<string, (Revision & { paragraphId: string; cell: { tableId: string } })[]> {
	const entries = new Map<
		string,
		(Revision & { paragraphId: string; cell: { tableId: string } })[]
	>();
	for (const block of blocks) {
		if (block.type !== 'table') continue;
		for (const row of block.rows)
			for (const cell of row) {
				const paragraphId = cell.paragraphs[0]?.id;
				if (!cell.cellRevision || !paragraphId) continue;
				entries.set(paragraphId, [
					{ ...cell.cellRevision, paragraphId, cell: { tableId: block.id } },
				]);
			}
	}
	return entries;
}

/** Removes `table`'s cell at row `row`, column `column`; the row goes when it has no cell left. */
function removeCell(table: Table, row: number, column: number): void {
	table.rows[row]!.splice(column, 1);
	if (table.rows[row]!.length) return;
	table.rows.splice(row, 1);
	table.rowProperties?.splice(row, 1);
}

/** Applies the resolution of `cell`'s revision in `table`. */
export function resolveCellMark(
	table: Table,
	row: number,
	column: number,
	mode: 'accept' | 'reject',
): void {
	// `.at()` rather than `rows[row][column]`: the indices are caller input, and a computed read
	// with a key such as '__proto__' would hand back a prototype to write to.
	const cell = table.rows.at(row)?.at(column);
	if (!cell?.cellRevision) return;
	const revision = cell.cellRevision;
	delete cell.cellRevision;
	const kind = revision.kind;
	if ((kind === 'cellInsert' && mode === 'reject') || (kind === 'cellDelete' && mode === 'accept'))
		removeCell(table, row, column);
	else if (kind === 'cellMerge' && mode === 'reject') {
		const original = revision.previousProperties?.verticalMerge as
			| TableCell['verticalMerge']
			| null;
		if (original) cell.verticalMerge = original;
		else delete cell.verticalMerge;
	}
}

/** Nested tables appear in a derived list. Remove the table from its owning cell too. */
export function removeEmptyTable(model: DocumentModel, blocks: Block[], index: number): void {
	const [table] = blocks.splice(index, 1);
	if (!table) return;
	for (const list of documentRevisionBlockLists(model))
		for (const block of list)
			if (block.type === 'table')
				for (const cells of block.rows)
					for (const cell of cells) {
						const at = cell.sourceBlocks?.indexOf(table) ?? -1;
						if (at >= 0) cell.sourceBlocks!.splice(at, 1);
					}
}

/** Accepts or rejects the cell revision `id`; a table left without rows goes too. */
export function resolveCellRevision(
	model: DocumentModel,
	id: string,
	mode: 'accept' | 'reject',
): DocumentModel {
	const next = structuredClone(model);
	for (const blocks of documentRevisionBlockLists(next))
		for (const [blockIndex, table] of blocks.entries()) {
			if (table.type !== 'table') continue;
			for (const [rowIndex, row] of table.rows.entries()) {
				const column = row.findIndex((cell) => cell.cellRevision?.id === id);
				if (column < 0) continue;
				resolveCellMark(table, rowIndex, column, mode);
				if (!table.rows.length) removeEmptyTable(next, blocks, blockIndex);
				return next;
			}
		}
	throw new Error(`No cell revision with id ${id} was found.`);
}
