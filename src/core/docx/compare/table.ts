import type { Block, Paragraph, Table } from '../model';
import { cellSourceBlocks } from '../cell-blocks';
import { tableGrid } from '../table-grid';
import type { TableCell, TableRowProperties } from '../table-model';
import type { CompareContext } from './context';
import { compareStory, wholeStory } from './story';
import {
	compareGrid,
	compareRowFormat,
	compareTableFormat,
	compareCellFormat,
	markTableCells,
} from './table-format';
import { combineTables, replacedOriginalRows, replacedRevisedRows } from './combine/table';
import { keptRow } from './kept-row';
import { columnChange, compareRowCells } from './table-column';
import { rowSteps, uniqueTextRows, type Row } from './table-rows';
import { compareStoryTextBoxes } from './text-boxes';

export { matchesRowsInPlace } from './table-rows';

/** A result row's properties; a row of the original keeps no content control. */
export function rowProperties(
	properties: TableRowProperties | undefined,
	revision?: TableRowProperties['revision'],
	original = false,
): TableRowProperties {
	const result: TableRowProperties = { ...properties };
	delete result.revision;
	delete result.insertion;
	if (original) delete result.contentControl;
	if (revision) result.revision = revision;
	return result;
}

export function paragraphsOf(blocks: Block[]): Paragraph[] {
	return blocks.filter((block): block is Paragraph => block.type === 'paragraph');
}

/** An original row shown deleted, the tables nested in its cells shown deleted too. */
function deletedRow(row: Row, context: CompareContext): Row {
	return row.map((cell) => {
		const blocks = wholeStory(cellSourceBlocks(cell), 'delete', context);
		const result: TableCell = { ...context.importCell(cell), paragraphs: paragraphsOf(blocks) };
		if (blocks.some((block) => block.type === 'table')) result.sourceBlocks = blocks;
		return result;
	});
}
function insertedRow(row: Row, context: CompareContext): Row {
	return row.map((cell) => ({
		...cell,
		paragraphs: paragraphsOf(wholeStory(cell.paragraphs, 'insert', context)),
	}));
}

/**
 * An original table shown deleted: every row is a tracked row deletion. The writer builds a new
 * table only from rows of one width, so a merged original table shows as deleted paragraphs.
 */
export function deletedTable(table: Table, context: CompareContext): Block[] {
	if (!table.rows.length) {
		context.warn('A deleted table with merged cells is shown as deleted paragraphs.');
		return wholeStory(
			table.rows.flatMap((row) => row.flatMap((cell) => cell.paragraphs)),
			'delete',
			context,
		);
	}
	const carried = context.combine && replacedOriginalRows(table, context);
	const result: Table = {
		...table,
		id: context.blockId(),
		rows: carried?.rows ?? table.rows.map((row) => deletedRow(row, context)),
		rowProperties:
			carried?.properties ??
			table.rows.map((_, index) =>
				rowProperties(table.rowProperties?.[index], context.revision('delete'), true),
			),
	};
	delete result.contentControl;
	const style = context.tableStyle(table.style);
	if (style) result.style = style;
	else delete result.style;
	return [result];
}

/** Paragraph ids cell by cell: what the writer treats as the structure of a table. */
export const tableLayout = (table: Table): string =>
	JSON.stringify(table.rows.map((row) => row.map((cell) => cell.paragraphs.map((p) => p.id))));

/** Whether the writer can save `result` over the revised table it came from. */
export function writable(result: Table, revised: Table, context: CompareContext): boolean {
	if (tableLayout(result) === context.sourceLayout(revised.id)) return true;
	// A comparison keeps the plain writer's limits: its results are held to what Word recorded.
	if (context.combine && revised.restructurable) return Boolean(tableGrid(result));
	const width = result.rows[0]?.length ?? 0;
	return Boolean(revised.structureEditable) && result.rows.every((row) => row.length === width);
}

/**
 * A revised table shown inserted: every row is a tracked row insertion. When accepting the
 * revised document's own changes restructured a table the writer cannot restructure, the table
 * is written anew (fresh ids), or as inserted paragraphs when its cells are merged.
 */
export function insertedTable(table: Table, context: CompareContext): Block[] {
	const carried = context.combine && replacedRevisedRows(table, context);
	const result: Table = {
		...table,
		rows: carried?.rows ?? table.rows.map((row) => insertedRow(row, context)),
		rowProperties:
			carried?.properties ??
			table.rows.map((_, index) =>
				rowProperties(table.rowProperties?.[index], context.revision('insert')),
			),
	};
	if (writable(result, table, context)) return [result];
	if (!table.rows.length) {
		context.warn('An inserted table with merged cells is shown as inserted paragraphs.');
		return paragraphsOf(
			wholeStory(
				table.rows.flatMap((row) => row.flatMap((cell) => cell.paragraphs)),
				'insert',
				context,
			),
		).map((paragraph) => ({ ...paragraph, id: context.blockId() }));
	}
	return [
		{
			...result,
			id: context.blockId(),
			rows: result.rows.map((row) =>
				row.map((cell) => ({
					...cell,
					paragraphs: cell.paragraphs.map((paragraph) => ({ ...paragraph, id: context.blockId() })),
				})),
			),
		},
	];
}

/**
 * Compares two tables row by row: rows with the same text pair, rows of a changed stretch pair
 * by their words, paired rows compare cell by cell and the rest are tracked row insertions and
 * deletions. A single changed column pairs every row in place. When the writer cannot
 * save the result, the table is shown replaced.
 */
export function compareTables(
	original: Table,
	revised: Table,
	context: CompareContext,
	compareCellTextBoxes: boolean,
): Block[] {
	if (context.combine) return combineTables(original, revised, context);
	const summary = { ...context.summary };
	const textBoxesMatched = context.textBoxesMatched;
	const originalTextRows = compareCellTextBoxes ? uniqueTextRows(original) : [];
	const revisedTextRows = compareCellTextBoxes ? uniqueTextRows(revised) : [];
	const rows: Row[] = [];
	const properties: TableRowProperties[] = [];
	const column = columnChange(original, revised, context);
	const steps = column
		? original.rows.map((_, i) => ({ kind: 'pair' as const, a: i, b: i }))
		: rowSteps(original, revised, context.granularity);
	if (steps.some((step) => step.kind === 'remerge'))
		return replacedTable(original, revised, context);
	for (const step of steps) {
		if (step.kind === 'remerge') continue;
		if (step.kind === 'pair') {
			const a = original.rows[step.a]!;
			const stableText = originalTextRows[step.a];
			const compareCellStories =
				step.a === step.b && stableText && stableText === revisedTextRows[step.b];
			rows.push(
				compareRowCells(a, revised.rows[step.b]!, column, context, (before, cell) => {
					const formatRevision = compareCellFormat(before, cell, context);
					const boxes = compareCellStories
						? compareStoryTextBoxes(before.paragraphs, cell.paragraphs, context, compareStory)
						: { original: before.paragraphs, revised: cell.paragraphs };
					return {
						...cell,
						...(formatRevision && { formatRevision }),
						paragraphs: paragraphsOf(compareStory(boxes.original, boxes.revised, context)),
					};
				}),
			);
			const row = rowProperties(revised.rowProperties?.[step.b]);
			const format = compareRowFormat(
				original.rowProperties?.[step.a],
				revised.rowProperties?.[step.b],
				context,
			);
			if (format) row.formatRevision = format;
			properties.push(row);
		} else if (step.kind === 'keep') {
			const kept = keptRow(original.rows[step.a]!, revised.rows[step.b]!, context);
			rows.push(kept);
			const row = rowProperties(revised.rowProperties?.[step.b]);
			const format = compareRowFormat(
				original.rowProperties?.[step.a],
				revised.rowProperties?.[step.b],
				context,
			);
			if (format) row.formatRevision = format;
			properties.push(row);
		} else if (step.kind === 'delete') {
			rows.push(deletedRow(original.rows[step.a]!, context));
			properties.push(
				rowProperties(original.rowProperties?.[step.a], context.revision('delete'), true),
			);
		} else {
			rows.push(insertedRow(revised.rows[step.b]!, context));
			properties.push(rowProperties(revised.rowProperties?.[step.b], context.revision('insert')));
		}
	}
	const result: Table = { ...revised, rows };
	const format = compareTableFormat(original, revised, context);
	if (format) result.formatRevision = format;
	const grid = compareGrid(original, revised, context);
	if (grid) result.gridRevision = grid;
	if (revised.rowProperties || properties.some((entry) => Object.keys(entry).length))
		result.rowProperties = properties;
	markTableCells(result, context);
	if (!writable(result, revised, context)) {
		Object.assign(context.summary, summary);
		context.textBoxesMatched = textBoxesMatched;
		return replacedTable(original, revised, context);
	}
	return [result];
}

export function replacedTable(original: Table, revised: Table, context: CompareContext): Block[] {
	context.warn(
		context.combine
			? 'The two copies of a table could not be merged, so it is shown twice: first as in the original, its rows marked deleted, then as in the revised document, its rows marked inserted. Rows a reviewer added are marked inserted in the copy they were added to. Check both before accepting all changes.'
			: 'A table whose rows or columns cannot be restructured is shown deleted and inserted whole.',
	);
	if (context.combine) context.combine.conflicts.text++;
	return [...deletedTable(original, context), ...insertedTable(revised, context)];
}
