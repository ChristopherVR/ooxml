import type { Table, TableCell } from '../model';
import type { CompareContext } from './context';
import { diffKeys } from './diff';
import { compareCellFormat } from './table-format';
import { rowKey } from './tokens';
import type { CompareGranularity } from './types';

export type Row = TableCell[];

/** Below this word overlap two rows of a changed stretch are a deletion and an insertion. */
const ROW_SIMILARITY = 0.25;

function rowWords(row: Row): string[] {
	return row
		.flatMap((cell) => cell.paragraphs)
		.flatMap((paragraph) => paragraph.runs.map((run) => run.text).join(''))
		.join(' ')
		.split(/\s+/u)
		.filter(Boolean);
}

/** Dice coefficient of the two rows' words. */
function similarity(a: Row, b: Row): number {
	const left = rowWords(a);
	const right = rowWords(b);
	if (!left.length && !right.length) return 1;
	const counts = new Map<string, number>();
	for (const word of left) counts.set(word, (counts.get(word) ?? 0) + 1);
	let shared = 0;
	for (const word of right) {
		const count = counts.get(word) ?? 0;
		if (count > 0) {
			shared++;
			counts.set(word, count - 1);
		}
	}
	return (2 * shared) / (left.length + right.length);
}

const nested = (row: Row) => row.some((cell) => cell.nestedTables?.length || cell.sourceBlocks);

/** Content of a cell with nested tables, without the identities that differ between packages. */
const nestedContent = (cell: TableCell) =>
	JSON.stringify([cell.nestedTables, cell.sourceBlocks], (key, value) =>
		key === 'id' ? undefined : value,
	);

/**
 * A row of the same text whose cells hold nested tables: kept as revised (nested tables are
 * read-only), with its cells' own property changes tracked when the cells line up.
 */
export function keptRow(a: Row, b: Row, context: CompareContext): Row {
	const lined =
		a.length === b.length &&
		a.every(
			(cell, index) =>
				cell.gridSpan === b[index]!.gridSpan && cell.verticalMerge === b[index]!.verticalMerge,
		);
	if (
		context.compareFormatting &&
		(!lined || a.some((cell, index) => nestedContent(cell) !== nestedContent(b[index]!)))
	) {
		context.omitted.add('tableFormatting');
		context.warn('Formatting changes inside nested tables are kept as revised.');
	}
	if (!lined) return b;
	return b.map((cell, index) => {
		const formatRevision = compareCellFormat(a[index]!, cell, context);
		return formatRevision ? { ...cell, formatRevision } : cell;
	});
}

/** Rows that can be compared cell by cell: same cells, no nested tables. */
function comparable(a: Row, b: Row): boolean {
	return (
		a.length === b.length &&
		a.every(
			(cell, index) =>
				cell.gridSpan === b[index]!.gridSpan &&
				cell.verticalMerge === b[index]!.verticalMerge &&
				!cell.nestedTables?.length &&
				!b[index]!.nestedTables?.length &&
				!cell.sourceBlocks &&
				!b[index]!.sourceBlocks,
		)
	);
}

/** Stable visible row text distinguishes cell stories without using the drawing's own text. */
export function uniqueTextRows(table: Table): (string | undefined)[] {
	const counts = new Map<string, number>();
	const rows = table.rows.map((row) => {
		const values = row.map((cell) =>
			cell.paragraphs.map((paragraph) =>
				paragraph.runs
					.filter((run) => !run.image)
					.map((run) => run.text)
					.join(''),
			),
		);
		if (!values.some((cell) => cell.some((text) => text.trim()))) return undefined;
		const key = JSON.stringify(values);
		counts.set(key, (counts.get(key) ?? 0) + 1);
		return key;
	});
	return rows.map((key) => (key && counts.get(key) === 1 ? key : undefined));
}

type RowStep =
	| { kind: 'pair'; a: number; b: number }
	/** The same text in cells that cannot be compared (nested tables): the revised row as it is. */
	| { kind: 'keep'; a: number; b: number }
	/** The same text merged differently: only a replaced table restores both merges. */
	| { kind: 'remerge' }
	| { kind: 'delete'; a: number }
	| { kind: 'insert'; b: number };

/** Pairs the rows of a changed stretch in order, maximising their total similarity. */
function pairGap(original: Row[], revised: Row[], aRows: number[], bRows: number[]): RowStep[] {
	const n = aRows.length;
	const m = bRows.length;
	const score = Array.from({ length: n + 1 }, () => new Float64Array(m + 1));
	for (let i = n - 1; i >= 0; i--)
		for (let j = m - 1; j >= 0; j--) {
			const a = original[aRows[i]!]!;
			const b = revised[bRows[j]!]!;
			const value = similarity(a, b);
			const pair = comparable(a, b) && value >= ROW_SIMILARITY ? value + score[i + 1]![j + 1]! : -1;
			score[i]![j] = Math.max(pair, score[i + 1]![j]!, score[i]![j + 1]!);
		}
	const steps: RowStep[] = [];
	let i = 0;
	let j = 0;
	while (i < n && j < m) {
		const a = original[aRows[i]!]!;
		const b = revised[bRows[j]!]!;
		const value = similarity(a, b);
		if (
			comparable(a, b) &&
			value >= ROW_SIMILARITY &&
			score[i]![j] === value + score[i + 1]![j + 1]!
		) {
			steps.push({ kind: 'pair', a: aRows[i++]!, b: bRows[j++]! });
		} else if (score[i]![j] === score[i + 1]![j]) steps.push({ kind: 'delete', a: aRows[i++]! });
		else steps.push({ kind: 'insert', b: bRows[j++]! });
	}
	while (i < n) steps.push({ kind: 'delete', a: aRows[i++]! });
	while (j < m) steps.push({ kind: 'insert', b: bRows[j++]! });
	return steps;
}

export function rowSteps(
	original: Table,
	revised: Table,
	granularity: CompareGranularity,
): RowStep[] {
	const keys = (table: Table) => table.rows.map((row) => rowKey(row, granularity));
	const steps: RowStep[] = [];
	let aGap: number[] = [];
	let bGap: number[] = [];
	const flush = () => {
		steps.push(...pairGap(original.rows, revised.rows, aGap, bGap));
		aGap = [];
		bGap = [];
	};
	for (const op of diffKeys(keys(original), keys(revised))) {
		if (op.kind === 'delete') aGap.push(op.aIndex);
		else if (op.kind === 'insert') bGap.push(op.bIndex);
		else {
			flush();
			// Same text, but compared cell by cell for formatting when the cells line up.
			const a = original.rows[op.aIndex]!;
			const b = revised.rows[op.bIndex]!;
			if (comparable(a, b)) steps.push({ kind: 'pair', a: op.aIndex, b: op.bIndex });
			else if (nested(a) || nested(b)) steps.push({ kind: 'keep', a: op.aIndex, b: op.bIndex });
			// Merged differently: the table is shown replaced, which restores either merge.
			else steps.push({ kind: 'remerge' });
		}
	}
	flush();
	return steps;
}

/** True when the table comparison pairs every row at its existing position. */
export function matchesRowsInPlace(
	original: Table,
	revised: Table,
	granularity: CompareGranularity,
): boolean {
	return (
		original.rows.length === revised.rows.length &&
		rowSteps(original, revised, granularity).every(
			(step) => step.kind === 'pair' && step.a === step.b,
		)
	);
}
