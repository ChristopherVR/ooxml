// Combining the tables of two reviewed copies: the rows both copies started from pair, rows either
// copy inserted or deleted keep that copy's tracked change, and paired cells combine as stories.
import { cellSourceBlocks } from '../../cell-blocks';
import type { Block, Revision, Table, TableCell } from '../../model';
import {
	CELL_PROPERTY_KEYS,
	ROW_PROPERTY_KEYS,
	TABLE_PROPERTY_KEYS,
} from '../../property-revisions';
import type { TableRowProperties } from '../../table-model';
import type { CompareContext } from '../context';
import { keptRow } from '../kept-row';
import { compareStory, compareWholeStory } from '../story';
import { paragraphsOf, replacedTable, rowProperties, writable } from '../table';
import {
	compareCellFormat,
	compareGrid,
	compareRowFormat,
	compareTableFormat,
	markTableCells,
} from '../table-format';
import { rowSteps, type Row } from '../table-rows';
import { compareStoryTextBoxes } from '../text-boxes';
import { rowKey } from '../tokens';
import { baseRow, insertedRowText, originOf, rowInsertionOf } from './revisions';
import {
	combinedGrid,
	matchColumns,
	sharedColumns,
	withLoneColumns,
	type RowSource,
} from './columns';
import { carriedStory } from './story';

interface Formatted {
	formatRevision?: Revision;
}

/**
 * The tracked property change of one of the copies with the properties it left, or the change
 * between two copies that tracked none.
 */
function combinedFormat<T extends Formatted>(
	a: T,
	b: T,
	keys: readonly (keyof T)[],
	context: CompareContext,
	compare: () => Revision | undefined,
): Partial<T> & Formatted {
	const { combine } = context;
	const differs = keys.some(
		(key) => JSON.stringify(a[key] ?? null) !== JSON.stringify(b[key] ?? null),
	);
	const both = a.formatRevision && b.formatRevision;
	if (both && differs) combine!.conflicts.formatting++;
	if (a.formatRevision && (!both || (differs && combine!.formatting === 'original'))) {
		// Unset properties are written as undefined here and dropped by the caller.
		const taken = Object.fromEntries(keys.map((key) => [key, a[key]])) as Partial<T>;
		return { ...taken, formatRevision: a.formatRevision };
	}
	const formatRevision = b.formatRevision ?? compare();
	return (formatRevision ? { formatRevision } : {}) as Partial<T> & Formatted;
}

/** `target` with the properties of `patch`, an undefined one removed. */
function withProperties<T extends object>(target: T, patch: Partial<T>): T {
	return Object.fromEntries(
		Object.entries({ ...target, ...patch }).filter(([, value]) => value !== undefined),
	) as T;
}

function carriedRow(row: Row, context: CompareContext, own?: 'delete'): Row {
	return row.map((cell) => {
		const blocks = carriedStory(cellSourceBlocks(cell), 'original', context, own);
		const result: TableCell = { ...context.importCell(cell), paragraphs: paragraphsOf(blocks) };
		if (blocks.some((block) => block.type === 'table')) result.sourceBlocks = blocks;
		return result;
	});
}

const isDeleted = (properties: TableRowProperties | undefined) =>
	properties?.revision?.kind === 'delete';

/** A table only the original shows, inserted there with tracking. */
export function carriedTable(table: Table, context: CompareContext): Block[] {
	const result: Table = {
		...table,
		id: context.blockId(),
		rows: table.rows.map((row) => carriedRow(row, context)),
		rowProperties: table.rows.map((_, index) => {
			const properties = table.rowProperties?.[index];
			return trackedRow(properties, rowInsertionOf(properties), deletionOf(properties), true);
		}),
	};
	delete result.contentControl;
	const style = context.tableStyle(table.style);
	if (style) result.style = style;
	else delete result.style;
	return [result];
}

function combineCell(a: TableCell, b: TableCell, context: CompareContext): TableCell {
	const format = combinedFormat(a, b, CELL_PROPERTY_KEYS, context, () =>
		compareCellFormat(a, b, context),
	);
	const boxes = compareStoryTextBoxes(a.paragraphs, b.paragraphs, context, compareWholeStory);
	const cellRevision = b.cellRevision ?? a.cellRevision;
	return withProperties(b, {
		...format,
		...(cellRevision && { cellRevision }),
		paragraphs: paragraphsOf(compareStory(boxes.original, boxes.revised, context)),
	});
}

/** A row of one copy as the combination aligns it. */
interface SideRow {
	row: Row;
	properties: TableRowProperties | undefined;
	/** The row's tracked insertion, which the text both copies started from does not have. */
	insertion: Revision | undefined;
	/** The row before what was typed into it since, for finding it in the other copy. */
	text: Row;
}

interface RowPair {
	a: number;
	b: number;
	/** The row's cells do not line up for a comparison (nested tables). */
	kept: boolean;
}

function sideRows(table: Table): SideRow[] {
	return table.rows.map((row, index) => {
		const properties = table.rowProperties?.[index];
		const insertion = rowInsertionOf(properties);
		return {
			row,
			properties,
			insertion,
			text: insertion ? insertedRowText(row, insertion) : baseRow(row),
		};
	});
}

/** Pairs rows `from` of one copy with rows `to` of the other, by index and in order. */
function pairRows(
	a: readonly SideRow[],
	b: readonly SideRow[],
	from: readonly number[],
	to: readonly number[],
	context: CompareContext,
	accepts: (a: SideRow, b: SideRow) => boolean = () => true,
): { pairs: RowPair[]; remerged: boolean } {
	const table = (rows: readonly SideRow[], indices: readonly number[]): Table => ({
		type: 'table',
		id: '',
		rows: indices.map((index) => rows[index]!.text),
	});
	const steps = rowSteps(table(a, from), table(b, to), context.granularity);
	return {
		pairs: steps.flatMap((step) => {
			if (step.kind !== 'pair' && step.kind !== 'keep') return [];
			const pair = { a: from[step.a]!, b: to[step.b]!, kept: step.kind === 'keep' };
			return accepts(a[pair.a]!, b[pair.b]!) ? [pair] : [];
		}),
		remerged: steps.some((step) => step.kind === 'remerge'),
	};
}

const range = (from: number, until: number) =>
	Array.from({ length: Math.max(0, until - from) }, (_, offset) => from + offset);

/**
 * The rows both copies have, in order; undefined when they merge the same cells differently. The
 * rows both started from pair first, then between them the rows one reviewer inserted in both
 * copies, and last a row one copy accepted or both reviewers added.
 */
function alignRows(
	a: readonly SideRow[],
	b: readonly SideRow[],
	context: CompareContext,
): RowPair[] | undefined {
	const refine = (
		pairs: readonly RowPair[],
		find: (from: number[], to: number[]) => RowPair[],
	): RowPair[] => {
		const result: RowPair[] = [];
		let [i, j] = [0, 0];
		for (const pair of [...pairs, { a: a.length, b: b.length, kept: false }]) {
			if (pair.a > i && pair.b > j) result.push(...find(range(i, pair.a), range(j, pair.b)));
			if (pair.a < a.length) result.push(pair);
			[i, j] = [pair.a + 1, pair.b + 1];
		}
		return result;
	};
	const base = (rows: readonly SideRow[]) =>
		range(0, rows.length).filter((index) => !rows[index]!.insertion);
	const started = pairRows(a, b, base(a), base(b), context);
	if (started.remerged) return undefined;
	const inserted = refine(started.pairs, (from, to) => {
		const origins = (rows: readonly SideRow[], indices: readonly number[]) =>
			new Set(indices.flatMap((index) => originOf(rows[index]!.insertion) ?? []));
		const [left, right] = [origins(a, from), origins(b, to)];
		const shared = (rows: readonly SideRow[], indices: readonly number[]) =>
			indices.filter((index) => {
				const origin = originOf(rows[index]!.insertion);
				return origin !== undefined && left.has(origin) && right.has(origin);
			});
		return pairRows(
			a,
			b,
			shared(a, from),
			shared(b, to),
			context,
			(one, other) => originOf(one.insertion) === originOf(other.insertion),
		).pairs;
	});
	const keyOf = ({ text }: SideRow) => rowKey(text, context.granularity);
	return refine(
		inserted,
		(from, to) =>
			pairRows(
				a,
				b,
				from,
				to,
				context,
				(one, other) =>
					Boolean(one.insertion) !== Boolean(other.insertion) || keyOf(one) === keyOf(other),
			).pairs,
	);
}

/** The properties of a result row with its tracked insertion and deletion. */
function trackedRow(
	properties: TableRowProperties | undefined,
	insertion: Revision | undefined,
	deletion: Revision | undefined,
	original = false,
): TableRowProperties {
	const result = rowProperties(properties, deletion ?? insertion, original);
	if (deletion && insertion) result.insertion = insertion;
	return result;
}

const deletionOf = (properties: TableRowProperties | undefined): Revision | undefined =>
	isDeleted(properties) ? properties!.revision : undefined;

/** The rows of the original where a table is shown twice: hers stay, the others show deleted. */
export function replacedOriginalRows(
	table: Table,
	context: CompareContext,
): { rows: Row[]; properties: TableRowProperties[] } {
	const rows = sideRows(table);
	return {
		rows: rows.map(({ row, insertion }) =>
			carriedRow(row, context, insertion ? undefined : 'delete'),
		),
		properties: rows.map(({ properties, insertion }) =>
			trackedRow(
				properties,
				insertion,
				deletionOf(properties) ?? (insertion ? undefined : context.revision('delete')),
				true,
			),
		),
	};
}

/** The rows of the revised table there: those tracked as inserted stay, the others show inserted. */
export function replacedRevisedRows(
	table: Table,
	context: CompareContext,
): { rows: Row[]; properties: TableRowProperties[] } {
	const rows = sideRows(table);
	return {
		rows: rows.map(({ row, insertion }) => (insertion ? row : addedRow(row, context))),
		properties: rows.map(({ properties, insertion }) =>
			trackedRow(properties, insertion ?? context.revision('insert'), deletionOf(properties)),
		),
	};
}

const addedRow = (row: Row, context: CompareContext): Row =>
	row.map((cell) => ({
		...cell,
		paragraphs: paragraphsOf(carriedStory(cell.paragraphs, 'revised', context, 'insert')),
	}));

export function combineTables(original: Table, revised: Table, context: CompareContext): Block[] {
	const saved = {
		summary: { ...context.summary },
		conflicts: { ...context.combine!.conflicts },
		overlaps: [...context.combine!.overlappingMoves],
		boxes: context.textBoxesMatched,
	};
	const columns = matchColumns(original, revised, context);
	if (columns === 'unmatched') return replacedTable(original, revised, context);
	const [aRows, bRows] = columns
		? [
				sideRows(sharedColumns(original, columns, 'a')),
				sideRows(sharedColumns(revised, columns, 'b')),
			]
		: [sideRows(original), sideRows(revised)];
	const pairs = alignRows(aRows, bRows, context);
	if (!pairs) return replacedTable(original, revised, context);
	const rows: Row[] = [];
	const properties: TableRowProperties[] = [];
	const sources: RowSource[] = [];
	const add = (source: RowSource, row: Row, rowFormat: TableRowProperties) => {
		sources.push(source);
		rows.push(row);
		properties.push(rowFormat);
	};
	let nextA = 0;
	let nextB = 0;
	/** The rows only one copy has before these positions, the original's first. */
	const alone = (untilA: number, untilB: number) => {
		for (; nextA < untilA; nextA++) {
			const { row, properties: own, insertion } = aRows[nextA]!;
			add(
				{ a: nextA },
				carriedRow(row, context, insertion ? undefined : 'delete'),
				trackedRow(
					own,
					insertion,
					deletionOf(own) ?? (insertion ? undefined : context.revision('delete')),
					true,
				),
			);
		}
		for (; nextB < untilB; nextB++) {
			const { row, properties: own, insertion } = bRows[nextB]!;
			const deletion = deletionOf(own);
			add(
				{ b: nextB },
				insertion ? row : addedRow(row, context),
				trackedRow(own, insertion ?? (deletion ? undefined : context.revision('insert')), deletion),
			);
		}
	};
	for (const { a, b, kept } of pairs) {
		alone(a, b);
		[nextA, nextB] = [a + 1, b + 1];
		const [before, after] = [aRows[a]!, bRows[b]!];
		add(
			{ a, b },
			kept
				? keptRow(before.row, after.row, context)
				: after.row.map((cell, column) => combineCell(before.row[column]!, cell, context)),
			withProperties(
				trackedRow(
					after.properties,
					after.insertion ?? before.insertion,
					deletionOf(after.properties) ?? deletionOf(before.properties),
				),
				combinedFormat(
					before.properties ?? {},
					after.properties ?? {},
					ROW_PROPERTY_KEYS,
					context,
					() => compareRowFormat(before.properties, after.properties, context),
				),
			),
		);
	}
	alone(aRows.length, bRows.length);
	const format = combinedFormat(original, revised, TABLE_PROPERTY_KEYS, context, () =>
		compareTableFormat(original, revised, context),
	);
	if (format.style !== undefined) {
		const style = context.tableStyle(format.style);
		if (style) format.style = style;
		else delete format.style;
	}
	const result = withProperties(revised, {
		...format,
		rows: columns ? withLoneColumns(rows, sources, columns, original, revised, context) : rows,
	});
	if (original.gridRevision && !result.gridRevision) context.omitted.add('tableFormatting');
	if (columns) Object.assign(result, combinedGrid(columns, original, revised, context));
	const grid =
		result.gridRevision ??
		(original.gridRevision || columns ? undefined : compareGrid(original, revised, context));
	if (grid) result.gridRevision = grid;
	if (revised.rowProperties || properties.some((entry) => Object.keys(entry).length))
		result.rowProperties = properties;
	markTableCells(result, context);
	if (writable(result, revised, context)) return [result];
	Object.assign(context.summary, saved.summary);
	Object.assign(context.combine!.conflicts, saved.conflicts);
	context.combine!.overlappingMoves = new Map(saved.overlaps);
	context.textBoxesMatched = saved.boxes;
	return replacedTable(original, revised, context);
}
