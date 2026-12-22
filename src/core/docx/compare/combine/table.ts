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
import { compareStory } from '../story';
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
import { baseRowIndices, baseTable } from './revisions';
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
			return rowProperties(properties, properties?.revision, true);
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
	const boxes = compareStoryTextBoxes(a.paragraphs, b.paragraphs, context, compareStory);
	const cellRevision = b.cellRevision ?? a.cellRevision;
	return withProperties(b, {
		...format,
		...(cellRevision && { cellRevision }),
		paragraphs: paragraphsOf(compareStory(boxes.original, boxes.revised, context)),
	});
}

export function combineTables(original: Table, revised: Table, context: CompareContext): Block[] {
	const saved = {
		summary: { ...context.summary },
		conflicts: { ...context.combine!.conflicts },
		boxes: context.textBoxesMatched,
	};
	const [aRows, bRows] = [baseRowIndices(original), baseRowIndices(revised)];
	const steps = rowSteps(baseTable(original), baseTable(revised), context.granularity);
	if (steps.some((step) => step.kind === 'remerge'))
		return replacedTable(original, revised, context);
	const rows: Row[] = [];
	const properties: TableRowProperties[] = [];
	const add = (row: Row, rowFormat: TableRowProperties) => {
		rows.push(row);
		properties.push(rowFormat);
	};
	const keyOf = (row: Row) => rowKey(row, context.granularity);
	let nextA = 0;
	let nextB = 0;
	/** The rows each copy inserted before these positions; the same row in both is shown once. */
	const insertedRows = (untilA: number, untilB: number) => {
		const shared = new Set(revised.rows.slice(nextB, untilB).map(keyOf));
		for (; nextA < untilA; nextA++) {
			const row = original.rows[nextA]!;
			const own = original.rowProperties?.[nextA];
			if (!shared.has(keyOf(row)))
				add(carriedRow(row, context), rowProperties(own, own?.revision, true));
		}
		for (; nextB < untilB; nextB++) {
			const own = revised.rowProperties?.[nextB];
			add(revised.rows[nextB]!, rowProperties(own, own?.revision));
		}
	};
	for (const step of steps) {
		if (step.kind === 'remerge') continue;
		if (step.kind === 'delete') {
			const index = aRows[step.a]!;
			insertedRows(index, nextB);
			nextA = index + 1;
			const own = original.rowProperties?.[index];
			const revision = isDeleted(own) ? own!.revision : context.revision('delete');
			add(carriedRow(original.rows[index]!, context, 'delete'), rowProperties(own, revision, true));
			continue;
		}
		const at = bRows[step.b]!;
		const own = revised.rowProperties?.[at];
		if (step.kind === 'insert') {
			insertedRows(nextA, at);
			nextB = at + 1;
			const revision = isDeleted(own) ? own!.revision : context.revision('insert');
			const row = revised.rows[at]!.map((cell) => ({
				...cell,
				paragraphs: paragraphsOf(carriedStory(cell.paragraphs, 'revised', context, 'insert')),
			}));
			add(row, rowProperties(own, revision));
			continue;
		}
		const index = aRows[step.a]!;
		insertedRows(index, at);
		nextA = index + 1;
		nextB = at + 1;
		const before = original.rowProperties?.[index];
		const [a, b] = [original.rows[index]!, revised.rows[at]!];
		const revision = isDeleted(own)
			? own!.revision
			: isDeleted(before)
				? before!.revision
				: undefined;
		add(
			step.kind === 'keep'
				? keptRow(a, b, context)
				: b.map((cell, column) => combineCell(a[column]!, cell, context)),
			withProperties(
				rowProperties(own, revision),
				combinedFormat(before ?? {}, own ?? {}, ROW_PROPERTY_KEYS, context, () =>
					compareRowFormat(before, own, context),
				),
			),
		);
	}
	insertedRows(original.rows.length, revised.rows.length);
	const format = combinedFormat(original, revised, TABLE_PROPERTY_KEYS, context, () =>
		compareTableFormat(original, revised, context),
	);
	if (format.style !== undefined) {
		const style = context.tableStyle(format.style);
		if (style) format.style = style;
		else delete format.style;
	}
	const result = withProperties(revised, { ...format, rows });
	if (original.gridRevision && !revised.gridRevision) context.omitted.add('tableFormatting');
	const grid =
		revised.gridRevision ??
		(original.gridRevision ? undefined : compareGrid(original, revised, context));
	if (grid) result.gridRevision = grid;
	if (revised.rowProperties || properties.some((entry) => Object.keys(entry).length))
		result.rowProperties = properties;
	markTableCells(result, context);
	if (writable(result, revised, context)) return [result];
	Object.assign(context.summary, saved.summary);
	Object.assign(context.combine!.conflicts, saved.conflicts);
	context.textBoxesMatched = saved.boxes;
	return replacedTable(original, revised, context);
}
