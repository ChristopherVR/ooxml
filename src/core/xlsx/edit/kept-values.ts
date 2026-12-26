// Whether a step left what cells hold and which rows show alone. Excel computes nothing after such
// an edit, and raises no Calculate event for it, although the engine here still refreshes what reads
// a format (CELL).
import { type Cell, type RowInfo, isCellError } from '../model';
import type { HistoryEntry, Snapshot } from './history';
import type { WorkbookChangeKind } from './types';

type Stored = readonly [row: number, col: number, cell: Cell];

const same = (a: Cell['value'], b: Cell['value']): boolean =>
	a === b || (isCellError(a) && isCellError(b) && a.error === b.error);

/** The index of the next cell from `i` on that holds more than a format. */
function filled(cells: readonly Stored[], i: number): number {
	while (i < cells.length) {
		const { value, formula } = cells[i]![2];
		if (value !== null || formula !== undefined) break;
		i++;
	}
	return i;
}

/** The rows a snapshot of row metadata has hidden, in order. */
function hiddenRows(snapshot: Snapshot): string {
	let rows: Iterable<readonly [number, RowInfo | undefined]> = [];
	if (snapshot.kind === 'rowInfo') rows = snapshot.rows;
	else if (snapshot.kind === 'parts') rows = snapshot.data.rowInfo ?? [];
	const hidden: number[] = [];
	for (const [row, info] of rows) if (info?.hidden) hidden.push(row);
	return hidden.sort((a, b) => a - b).join();
}

/**
 * Whether these entries of a command of `kind` keep every value and formula. A command that writes
 * cells or moves them never does, even when it writes what was there: Excel computes after it, and
 * after a filter and a row that hides or shows.
 */
export function keepsValues(kind: WorkbookChangeKind, entries: readonly HistoryEntry[]): boolean {
	if (kind !== 'format' && kind !== 'view' && kind !== 'annotations') return false;
	return entries.every(({ before, after }) => {
		if (before.kind === 'parts' && before.parts.includes('autoFilter')) return false;
		if (before.kind === 'parts' || before.kind === 'rowInfo')
			return hiddenRows(before) === hiddenRows(after);
		if (before.kind !== 'cells' || after.kind !== 'cells') return before.kind === 'panes';
		for (let i = 0, j = 0; ; i++, j++) {
			i = filled(before.cells, i);
			j = filled(after.cells, j);
			const a = before.cells[i];
			const b = after.cells[j];
			if (!a || !b) return a === b;
			if (a[0] !== b[0] || a[1] !== b[1]) return false;
			if (a[2].formula !== b[2].formula || !same(a[2].value, b[2].value)) return false;
		}
	});
}
