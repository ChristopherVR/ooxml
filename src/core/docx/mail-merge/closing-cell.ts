// A complex field that begins before a table and ends in it. Its instruction and the start of its
// saved result stand in the paragraphs above; the rest of the result is the start of the first
// cell. That rest is read in front of the table, which makes the field whole, so it can be
// evaluated. When it gets a new result, the result goes above the table and the cell keeps what
// follows the field; when it keeps its saved result, the cell keeps its part of it. A field that
// ends in a later cell would take rows and cells with its result, and one whose instruction runs
// into the table has no readable branch there: both keep their saved result.
import { cellSourceBlocks } from '../cell-blocks';
import type { Block, Paragraph, Table, TableCell, TextRun } from '../model';

/**
 * Stands where the paragraphs above end and the cell begins. It is told by its identity, and gone
 * once the field around it has a new result.
 */
export const CELL_START: TextRun = Object.freeze({ text: '' });

/** Whether `runs` leave exactly one field open, in its result. */
function resultOpen(blocks: readonly Block[]): boolean {
	const open: boolean[] = [];
	for (const block of blocks)
		for (const { fieldChar } of block.type === 'paragraph' ? block.runs : []) {
			if (fieldChar === 'begin') open.push(false);
			else if (fieldChar === 'separate' && open.length) open[open.length - 1] = true;
			else if (fieldChar === 'end') open.pop();
		}
	return open.length === 1 && open[0]!;
}

/** `table` with `read` applied to the blocks of its first cell. */
function withFirstCell(table: Table, read: (blocks: Block[]) => Block[]): Table {
	const [top, ...rows] = table.rows;
	const [cell, ...cells] = top!;
	const blocks = read(cellSourceBlocks(cell!));
	const next: TableCell = {
		...cell!,
		paragraphs: blocks.filter((item) => item.type === 'paragraph'),
		...(cell!.sourceBlocks && { sourceBlocks: blocks }),
	};
	return { ...table, rows: [[next, ...cells], ...rows] };
}

export interface ClosedInCell {
	/** The blocks before the table, the last one with `CELL_START` and the field's part of the cell. */
	group: [Paragraph, ...Block[]];
	/** The table without that part. */
	table: Table;
	/** `mapped`, which `table` became, with that part (`start`) in front of its first cell again. */
	reopen(mapped: Table, start: readonly TextRun[]): Table;
}

/**
 * The end of the field that `before` leaves open, when it is in the first paragraph of the table's
 * first cell; undefined when it is not, or when more than that one field is open.
 */
export function closeInFirstCell(before: readonly Block[], table: Table): ClosedInCell | undefined {
	const [head, ...others] = before;
	const last = before.at(-1);
	const cell = table.rows[0]?.[0];
	const first = cell && cellSourceBlocks(cell)[0];
	if (head?.type !== 'paragraph' || last?.type !== 'paragraph' || first?.type !== 'paragraph')
		return undefined;
	if (!resultOpen(before)) return undefined;
	let depth = 1;
	const end = first.runs.findIndex(({ fieldChar }) => {
		if (fieldChar === 'begin') depth++;
		else if (fieldChar === 'end') depth--;
		return depth === 0;
	});
	if (end < 0) return undefined;
	const start = first.runs.slice(0, end + 1);
	const rest = first.runs.slice(end + 1);
	const left: Paragraph = { ...first, runs: rest.length ? rest : [{ text: '' }] };
	const without = withFirstCell(table, (blocks) => [left, ...blocks.slice(1)]);
	const closed: Paragraph = { ...last, runs: [...last.runs, CELL_START, ...start] };
	return {
		group: others.length ? [head, ...others.slice(0, -1), closed] : [closed],
		table: without,
		reopen(mapped, own) {
			if (mapped === without && own.length === start.length)
				if (own.every((run, index) => run === start[index])) return table;
			return withFirstCell(mapped, (blocks) => {
				const [now, ...following] = blocks;
				if (now === left) return [{ ...first, runs: [...own, ...rest] }, ...following];
				return now?.type === 'paragraph'
					? [{ ...now, runs: [...own, ...now.runs] }, ...following]
					: [{ ...first, runs: [...own] }, ...blocks];
			});
		},
	};
}
