import { cellSourceBlocks } from '../cell-blocks';
import type { Block, Paragraph, Table, TableCell } from '../model';
import type { CompareContext } from './context';
import { compareStory } from './story';
import { compareCellFormat } from './table-format';
import { compareStoryTextBoxes } from './text-boxes';
import type { Row } from './table-rows';

/** Content of a cell with nested tables, without the identities that differ between packages. */
const nestedContent = (cell: TableCell) =>
	JSON.stringify([cell.nestedTables, cell.sourceBlocks], (key, value) =>
		key === 'id' ? undefined : value,
	);

const tablesOf = (blocks: Block[]) =>
	blocks.filter((block): block is Table => block.type === 'table');

/**
 * The blocks of a revised cell with nested tables compared with the original cell's: its own
 * paragraphs and each nested table (row by row, its formatting tracked as in the body). Undefined
 * when the result could not be saved over the revised cell: the writer patches nested tables in
 * place by position, so each must come out as the same table, compared in place.
 */
function compareCellBlocks(a: TableCell, b: TableCell, context: CompareContext) {
	const before = cellSourceBlocks(a);
	const after = cellSourceBlocks(b);
	const revisedTables = tablesOf(after);
	if (tablesOf(before).length !== revisedTables.length) return undefined;
	const summary = { ...context.summary };
	const matched = context.textBoxesMatched;
	const boxes = context.compareTextBoxes
		? compareStoryTextBoxes(before, after, context, compareStory)
		: { original: before, revised: after };
	const blocks = compareStory(boxes.original, boxes.revised, context, context.compareTextBoxes);
	const tables = tablesOf(blocks);
	if (
		tables.length === revisedTables.length &&
		tables.every((table, index) => table.id === revisedTables[index]!.id)
	)
		return blocks;
	Object.assign(context.summary, summary);
	context.textBoxesMatched = matched;
	return undefined;
}

/**
 * A row of the same text whose cells hold nested tables: each cell's paragraphs and nested
 * tables are compared in place (text, run, paragraph and table formatting), and its own property
 * changes tracked, when the cells line up. A cell whose nested tables cannot be compared in place
 * keeps the revised content, reported as `tableFormatting`.
 */
export function keptRow(a: Row, b: Row, context: CompareContext): Row {
	const lined =
		a.length === b.length &&
		a.every(
			(cell, index) =>
				cell.gridSpan === b[index]!.gridSpan && cell.verticalMerge === b[index]!.verticalMerge,
		);
	const keep = () => {
		context.omitted.add('tableFormatting');
		context.warn(
			'Changes inside nested tables that cannot be compared in place are kept as revised.',
		);
	};
	if (!lined) {
		if (a.some((cell, index) => nestedContent(cell) !== nestedContent(b[index] ?? cell))) keep();
		return b;
	}
	return b.map((cell, index) => {
		const original = a[index]!;
		const formatRevision = compareCellFormat(original, cell, context);
		const blocks =
			cell.sourceBlocks || original.sourceBlocks
				? compareCellBlocks(original, cell, context)
				: undefined;
		if (!blocks && nestedContent(original) !== nestedContent(cell)) keep();
		return {
			...cell,
			...(formatRevision && { formatRevision }),
			...(blocks && {
				paragraphs: blocks.filter((block): block is Paragraph => block.type === 'paragraph'),
				...(cell.sourceBlocks && { sourceBlocks: blocks }),
			}),
		};
	});
}
