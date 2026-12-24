// A table of a sheet, the cells that hold its names and totals, and what refers to it.
import { snapshotEqual } from '../../collab/merge-values';
import type { CellRange } from '../address';
import type { MergeContext } from './merge-bundles';
import { parseKey } from './merge-entries';
import { changedCells, describedRows } from './merge-geometry';
import { namesWord } from './merge-refs';
import { valuesAt } from './merge-walk';
import { isRecord } from './schema';

const tablesAt = (context: MergeContext, key: string) => valuesAt(context.entries, key);

export function tableNames(context: MergeContext, key: string): Set<string> {
	return new Set(
		tablesAt(context, key).flatMap((table) =>
			isRecord(table) ? [String(table.displayName), String(table.name)] : [],
		),
	);
}

/** Whether formulas that name a table or its columns can mean something else in another version. */
export function isRenamed(context: MergeContext, key: string): boolean {
	const [base, ...others] = tablesAt(context, key).map((table) =>
		isRecord(table)
			? [
					table.displayName,
					table.totalsRow,
					(table.columns as { name: string }[]).map(({ name }) => name),
				]
			: undefined,
	);
	return others.some((other) => !snapshotEqual(base, other));
}

/** Whether both versions gave the table another size or other rows, each in its own way. */
export function isReshaped(context: MergeContext, key: string): boolean {
	const [base, mine, theirs] = tablesAt(context, key).map((table) =>
		isRecord(table)
			? [table.range, table.headerRow, table.totalsRow, (table.columns as unknown[]).length]
			: undefined,
	);
	return !snapshotEqual(base, mine) && !snapshotEqual(base, theirs) && !snapshotEqual(mine, theirs);
}

/** The changed entries of a table: its definition, its names and totals, and what refers to it. */
export function tableKeys(context: MergeContext, key: string): string[] {
	const { changes, bySheet, mentions } = context;
	const tables = tablesAt(context, key);
	const rows = new Set(tables.flatMap(describedRows));
	const ranges = tables.flatMap((table) => (isRecord(table) ? [table.range as CellRange] : []));
	const cells = changedCells(bySheet.get(parseKey(key).id) ?? []).filter(
		({ at }) =>
			rows.has(at.row) && ranges.some(({ start, end }) => at.col >= start.col && at.col <= end.col),
	);
	const keys = [...(changes.has(key) ? [key] : []), ...cells.map((cell) => cell.key)];
	if (isRenamed(context, key))
		for (const name of tableNames(context, key))
			keys.push(...mentions.naming(changes, namesWord(name)));
	return keys;
}

export const changedTables = ({ bySheet }: MergeContext, sheet: string): string[] =>
	(bySheet.get(sheet) ?? []).filter((key) => parseKey(key).kind === 'tables');
