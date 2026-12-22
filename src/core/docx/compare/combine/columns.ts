// The columns of two copies of a table: those both have, and those only one reviewer inserted or
// removed. Only plain rectangular tables with a grid are matched, as in a comparison.
import { cellSourceBlocks } from '../../cell-blocks';
import type { Revision, Table, TableCell } from '../../model';
import type { CompareContext } from '../context';
import { diffKeys } from '../diff';
import type { Row } from '../table-rows';
import { rowKey } from '../tokens';
import { baseRow, baseRowIndices, originOf } from './revisions';
import { carriedStory } from './story';

/** A column of the result: its index in the copies that have it. */
interface Column {
	a?: number;
	b?: number;
	/** The kind of the change it is shown as, for a column one copy or both show as inserted. */
	inserted: boolean;
}

export interface Columns {
	entries: Column[];
	/** The columns both copies have, by their index in each. */
	shared: { a: number; b: number }[];
}

const insertionAt = (cell: TableCell | undefined): Revision | undefined =>
	cell?.cellRevision?.kind === 'cellInsert' ? cell.cellRevision : undefined;

/** A row whose cells each fill one column: no merges, no columns left empty, no nested tables. */
const isPlainRow = (table: Table, index: number, width: number): boolean => {
	const properties = table.rowProperties?.[index];
	const row = table.rows[index]!;
	return (
		row.length === width &&
		!properties?.gridBefore &&
		!properties?.gridAfter &&
		row.every(
			(cell) =>
				(cell.gridSpan ?? 1) === 1 &&
				!cell.verticalMerge &&
				cell.cellRevision?.kind !== 'cellMerge' &&
				cellSourceBlocks(cell).every((block) => block.type === 'paragraph'),
		)
	);
};

/**
 * Which cells a table tracks as inserted or merged, and by whom. A cell tracked as deleted is still in
 * its place, so it does not keep the other copy's cells from pairing by position.
 */
const cellChanges = (table: Table): string =>
	JSON.stringify(
		baseRowIndices(table).map((index) =>
			table.rows[index]!.map(({ cellRevision }) =>
				cellRevision && cellRevision.kind !== 'cellDelete'
					? `${cellRevision.kind} ${originOf(cellRevision)}`
					: '',
			),
		),
	);

/** The columns of a table as the matching reads them; undefined when it is not a plain grid. */
function columnsOf(table: Table) {
	const width = table.grid?.length ?? 0;
	const rows = baseRowIndices(table).map((index) => table.rows[index]!);
	if (!width || !rows.length) return undefined;
	if (!table.rows.every((_, index) => isPlainRow(table, index, width))) return undefined;
	return Array.from({ length: width }, (_, index) => {
		const cells = rows.map((row) => row[index]!);
		const insertion = insertionAt(cells[0]);
		return {
			index,
			cells,
			insertion: insertion && cells.every(insertionAt) ? insertion : undefined,
		};
	});
}

type SideColumn = NonNullable<ReturnType<typeof columnsOf>>[number];

const HAS_WORD = /[\p{L}\p{N}]/u;

/**
 * Pairs the columns of two copies. The columns both started from pair in order, or by their text
 * when one copy has one more without tracking; between them a column that both hold (a third
 * reviewer's, or the same one added twice) pairs too. Undefined when every column pairs in place,
 * `'unmatched'` when the columns cannot be told apart.
 */
export function matchColumns(
	original: Table,
	revised: Table,
	{ granularity }: CompareContext,
): Columns | 'unmatched' | undefined {
	const [a, b] = [columnsOf(original), columnsOf(revised)];
	// Cells of other tables pair by their position, which holds only while both copies inserted
	// and merged the same cells.
	if (!a || !b)
		return original.rows[0]?.length === revised.rows[0]?.length &&
			cellChanges(original) === cellChanges(revised)
			? undefined
			: 'unmatched';
	const sameRows = a[0]!.cells.length === b[0]!.cells.length;
	const baseText = ({ cells }: SideColumn) => rowKey(baseRow(cells), granularity);
	const fullText = ({ cells }: SideColumn) => rowKey(cells, granularity);
	const [left, right] = [a, b].map((columns) => columns.filter((column) => !column.insertion));
	const pairs: [number, number][] = [];
	if (left!.length === right!.length)
		pairs.push(
			...left!.map((column, order): [number, number] => [column.index, right![order]!.index]),
		);
	else {
		if (!sameRows) return 'unmatched';
		for (const op of diffKeys(left!.map(baseText), right!.map(baseText)))
			if (op.kind === 'equal') pairs.push([left![op.aIndex]!.index, right![op.bIndex]!.index]);
		if (pairs.length !== Math.min(left!.length, right!.length)) return 'unmatched';
	}
	const entries: Column[] = [];
	let [i, j] = [0, 0];
	const same = (one: SideColumn, other: SideColumn) => {
		if (one.insertion && other.insertion)
			if (originOf(one.insertion) === originOf(other.insertion)) return true;
		const text = fullText(one);
		return sameRows && HAS_WORD.test(text) && text === fullText(other);
	};
	const alone = (untilA: number, untilB: number) => {
		for (; i < untilA; i++) {
			let match = j;
			while (match < untilB && !same(a[i]!, b[match]!)) match++;
			if (match === untilB) {
				entries.push({ a: i, inserted: Boolean(a[i]!.insertion) });
				continue;
			}
			for (; j < match; j++) entries.push({ b: j, inserted: true });
			entries.push({ a: i, b: j++, inserted: true });
		}
		for (; j < untilB; j++) entries.push({ b: j, inserted: true });
	};
	for (const [ai, bi] of pairs) {
		alone(ai, bi);
		entries.push({ a: i++, b: j++, inserted: false });
	}
	alone(a.length, b.length);
	const shared = entries.flatMap((entry) =>
		entry.a === undefined || entry.b === undefined ? [] : [{ a: entry.a, b: entry.b }],
	);
	return shared.length === entries.length ? undefined : { entries, shared };
}

/** A copy of the table with only the columns both copies have. */
export const sharedColumns = (table: Table, { shared }: Columns, side: 'a' | 'b'): Table => ({
	...table,
	rows: table.rows.map((row) => shared.map((column) => row[column[side]]!)),
});

/** The rows a result row was made from, by index; a row only one copy has names one. */
export interface RowSource {
	a?: number;
	b?: number;
}

/**
 * Puts the columns only one copy has back among the shared columns of `rows`, each cell with the
 * tracked change its copy records for it, or one of the combination's own.
 */
export function withLoneColumns(
	rows: readonly Row[],
	sources: readonly RowSource[],
	{ entries }: Columns,
	original: Table,
	revised: Table,
	context: CompareContext,
): Row[] {
	const blank = (inserted: boolean): TableCell => ({
		paragraphs: [{ type: 'paragraph', id: context.blockId(), runs: [] }],
		cellRevision: context.revision(inserted ? 'cellInsert' : 'cellDelete'),
	});
	return rows.map((row, index) => {
		const source = sources[index]!;
		let next = 0;
		return entries.map(({ a, b, inserted }): TableCell => {
			if (a !== undefined && b !== undefined) return row[next++]!;
			const kind = inserted ? 'cellInsert' : 'cellDelete';
			if (b !== undefined) {
				if (source.b === undefined) return blank(inserted);
				const cell = revised.rows[source.b]![b]!;
				return { ...cell, cellRevision: cell.cellRevision ?? context.revision(kind) };
			}
			if (source.a === undefined) return blank(inserted);
			const cell = original.rows[source.a]![a!]!;
			const blocks = carriedStory(cellSourceBlocks(cell), 'original', context);
			return {
				...context.importCell(cell),
				cellRevision: cell.cellRevision ?? context.revision(kind),
				paragraphs: blocks.flatMap((block) => (block.type === 'paragraph' ? [block] : [])),
			};
		});
	});
}

/**
 * The grid of the combined table. As in a comparison, a column shown deleted stays outside it, and
 * the grid change holds the widths rejecting every column brings back.
 */
export function combinedGrid(
	{ entries }: Columns,
	original: Table,
	revised: Table,
	context: CompareContext,
): Pick<Table, 'grid' | 'gridRevision'> {
	const width = ({ a, b }: Column) => (b === undefined ? original.grid![a!]! : revised.grid![b]!);
	const before = entries.filter((entry) => !entry.inserted);
	return {
		grid: entries.filter((entry) => entry.inserted || entry.b !== undefined).map(width),
		...(context.compareFormatting && {
			gridRevision: {
				...context.revision('tableChange'),
				previousProperties: {
					grid: before.map((entry) =>
						entry.a === undefined ? width(entry) : original.grid![entry.a]!,
					),
				},
			},
		}),
	};
}
