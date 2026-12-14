import type { Table, TableCell } from '../model';
import type { CompareContext } from './context';
import { rowKey } from './tokens';

interface ColumnChange {
	index: number;
	kind: 'cellInsert' | 'cellDelete';
}

/**
 * Find the single gap that aligns every row. Matching whole columns from both ends
 * lets later rows disambiguate repeated labels without trying every possible gap.
 * Overlapping matches mean more than one column could have changed.
 */
export function columnChange(
	original: Table,
	revised: Table,
	context: CompareContext,
): ColumnChange | undefined {
	if (!context.compareFormatting || !original.structureEditable || !revised.structureEditable)
		return undefined;
	const a = original.grid?.length ?? 0;
	const b = revised.grid?.length ?? 0;
	if (!a || !b || Math.abs(a - b) !== 1 || original.rows.length !== revised.rows.length)
		return undefined;
	const [small, large] = a < b ? [original, revised] : [revised, original];
	const width = Math.min(a, b);
	if (small.rows.some((row, i) => row.length !== width || large.rows[i]!.length !== width + 1))
		return undefined;
	const matches = (left: number, right: number) =>
		small.rows.every(
			(row, i) =>
				rowKey([row[left]!], context.granularity) ===
				rowKey([large.rows[i]![right]!], context.granularity),
		);
	let prefix = 0;
	while (prefix < width && matches(prefix, prefix)) prefix++;
	let suffix = width;
	while (suffix > 0 && matches(suffix - 1, suffix)) suffix--;
	if (prefix !== suffix) return undefined;
	return { index: prefix, kind: a < b ? 'cellInsert' : 'cellDelete' };
}

/** A cell mark covers all its text. Deleted content needs fresh ids in the revised package. */
export function compareRowCells(
	before: TableCell[],
	after: TableCell[],
	change: ColumnChange | undefined,
	context: CompareContext,
	pair: (original: TableCell, revised: TableCell) => TableCell,
): TableCell[] {
	const row = after.map((cell, index) => {
		if (!change || index < change.index) return pair(before[index]!, cell);
		if (change.kind === 'cellDelete') return pair(before[index + 1]!, cell);
		if (index === change.index) return { ...cell, cellRevision: context.revision('cellInsert') };
		return pair(before[index - 1]!, cell);
	});
	if (change?.kind === 'cellDelete') {
		const cell = before[change.index]!;
		row.splice(change.index, 0, {
			...context.importCell(cell),
			cellRevision: context.revision('cellDelete'),
			paragraphs: cell.paragraphs.map((paragraph) => ({
				...context.importParagraph(paragraph),
				id: context.blockId(),
				runs: paragraph.runs.flatMap((run) => context.importRun(run) ?? []),
			})),
		});
	}
	return row;
}
