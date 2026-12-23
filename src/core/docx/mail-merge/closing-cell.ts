// A complex field that begins before a table and ends in it. Its instruction and the start of its
// saved result stand in the paragraphs above; the rest of the result is the start of the first
// cell. Moving that rest up in front of the table makes the field whole, so it can be evaluated,
// without touching the table's other cells. A field that ends in a later cell would take rows and
// cells with its result, and one whose instruction runs into the table has no readable branch
// there: both keep their saved result.
import { cellSourceBlocks } from '../cell-blocks';
import type { Block, Paragraph, Table, TextRun } from '../model';

/** For each field open after `runs`, whether its result has started. */
function openFields(runs: readonly TextRun[], open: boolean[]): boolean[] {
	for (const { fieldChar } of runs) {
		if (fieldChar === 'begin') open.push(false);
		else if (fieldChar === 'separate' && open.length) open[open.length - 1] = true;
		else if (fieldChar === 'end') open.pop();
	}
	return open;
}

/**
 * The end of the field that `before` leaves open, when it is in the first paragraph of the table's
 * first cell: `before` with that end on its last paragraph, and the table without it.
 */
export function closeInFirstCell(
	before: readonly Block[],
	table: Table,
): { group: [Paragraph, ...Block[]]; table: Table } | undefined {
	const head = before[0];
	const last = before.at(-1);
	if (head?.type !== 'paragraph' || last?.type !== 'paragraph') return undefined;
	const open: boolean[] = [];
	for (const block of before) if (block.type === 'paragraph') openFields(block.runs, open);
	if (!open.length || open.includes(false)) return undefined;
	const cell = table.rows[0]?.[0];
	const first = cell && cellSourceBlocks(cell)[0];
	if (!cell || first?.type !== 'paragraph') return undefined;
	let depth = open.length;
	const end = first.runs.findIndex(({ fieldChar }) => {
		if (fieldChar === 'begin') depth++;
		else if (fieldChar === 'end') depth--;
		return depth === 0;
	});
	if (end < 0) return undefined;
	const rest = first.runs.slice(end + 1);
	const left: Paragraph = { ...first, runs: rest.length ? rest : [{ text: '' }] };
	const without = {
		...cell,
		paragraphs: cell.paragraphs.map((item) => (item === first ? left : item)),
		...(cell.sourceBlocks && {
			sourceBlocks: cell.sourceBlocks.map((item) => (item === first ? left : item)),
		}),
	};
	const closed: Paragraph = { ...last, runs: [...last.runs, ...first.runs.slice(0, end + 1)] };
	return {
		group: before.length === 1 ? [closed] : [head, ...before.slice(1, -1), closed],
		table: {
			...table,
			rows: table.rows.map((row, index) => (index ? row : [without, ...row.slice(1)])),
		},
	};
}
