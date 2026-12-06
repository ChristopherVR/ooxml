// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The table references of a Word `=` formula field (ECMA-376 Part 1, 17.16.3, "= (Formula)"):
// ABOVE, BELOW, LEFT and RIGHT, which take the numbers next to the field's cell up to the first
// cell without one, and A1-style cell references and ranges (columns by letter, rows from 1).
// It imports nothing at run time: Update Field loads it (`loadFormulaTableReferences`).
import type { Block, Paragraph, Table, TableCell } from './model';

/** Resolves a reference of a formula to its numbers; undefined for a name it does not know. */
export type FormulaReferences = (name: string) => number[] | undefined;

interface CellAt {
	table: Table;
	row: number;
	cell: number;
}

const removed = (kind: string | undefined) => kind === 'delete' || kind === 'moveFrom';

function paragraphText(paragraph: Paragraph): string {
	return paragraph.runs
		.filter((run) => run.fieldCode === undefined && !run.fieldChar && !removed(run.revision?.kind))
		.map((run) => run.text)
		.join('');
}

function cellText(cell: TableCell): string {
	return (cell.sourceBlocks ?? cell.paragraphs)
		.map((block) => (block.type === 'paragraph' ? paragraphText(block) : ''))
		.join('');
}

/**
 * A number at the start of a cell, with its sign or parentheses, a currency sign, digit grouping
 * and a percent sign: Word reads `5 apples` as 5 and `(5)` as -5, and stops at `Q1 2024`.
 */
const LEADING_NUMBER = /^([-+]?)(\(?)[$\u20ac\u00a3\u00a5]?(\d[\d,]*(?:\.\d*)?|\.\d+)(%?)/u;

/** The number a cell holds, as Word reads it (measured with Word 16 through COM). */
export function cellNumber(text: string): number | undefined {
	const match = LEADING_NUMBER.exec(text.trim());
	if (!match) return undefined;
	const [, sign, paren, digits, percent] = match;
	const number = Number(digits!.replace(/,/g, '')) * (sign === '-' || paren ? -1 : 1);
	return percent ? number / 100 : number;
}

/** The first grid column of each cell of a row. */
function gridStarts(row: readonly TableCell[]): number[] {
	let column = 0;
	return row.map((cell) => {
		const start = column;
		column += Math.max(1, cell.gridSpan ?? 1);
		return start;
	});
}

/** The cell of `row` covering grid `column`, or undefined. */
function cellInColumn(row: readonly TableCell[], column: number): TableCell | undefined {
	const starts = gridStarts(row);
	const index = starts.findIndex(
		(start, i) => column >= start && column < start + Math.max(1, row[i]!.gridSpan ?? 1),
	);
	return index < 0 ? undefined : row[index];
}

/** The numbers of `cells` from the nearest on, up to the first cell without one. */
function adjacentNumbers(cells: readonly (TableCell | undefined)[]): number[] {
	const numbers: number[] = [];
	for (const cell of cells) {
		if (!cell) break;
		// A vertically merged continuation belongs to the cell it continues.
		if (cell.verticalMerge === 'continue') continue;
		const value = cellNumber(cellText(cell));
		if (value === undefined) break;
		numbers.push(value);
	}
	return numbers;
}

const CELL_RANGE = /^([A-Z]{1,2})(\d{1,4})(?::([A-Z]{1,2})(\d{1,4}))?$/;

const columnIndex = (letters: string) =>
	[...letters].reduce((total, letter) => total * 26 + letter.charCodeAt(0) - 64, 0) - 1;

/** The numbers an A1-style reference or range names in `table`. */
function rangeNumbers(table: Table, name: string): number[] | undefined {
	const match = CELL_RANGE.exec(name);
	if (!match) return undefined;
	const [c0, r0] = [columnIndex(match[1]!), Number(match[2]) - 1];
	const [c1, r1] = match[3] ? [columnIndex(match[3]), Number(match[4]) - 1] : [c0, r0];
	const numbers: number[] = [];
	for (let r = Math.min(r0, r1); r <= Math.max(r0, r1); r++)
		for (let c = Math.min(c0, c1); c <= Math.max(c0, c1); c++) {
			const cell = table.rows[r]?.[c];
			const value = cell && cellNumber(cellText(cell));
			if (value !== undefined) numbers.push(value);
		}
	return numbers;
}

function referencesAt({ table, row, cell }: CellAt): FormulaReferences {
	const cells = table.rows[row]!;
	const column = gridStarts(cells)[cell]!;
	return (name) => {
		switch (name) {
			case 'ABOVE':
				return adjacentNumbers(
					table.rows
						.slice(0, row)
						.reverse()
						.map((other) => cellInColumn(other, column)),
				);
			case 'BELOW':
				return adjacentNumbers(
					table.rows.slice(row + 1).map((other) => cellInColumn(other, column)),
				);
			case 'LEFT':
				return adjacentNumbers(cells.slice(0, cell).reverse());
			case 'RIGHT':
				return adjacentNumbers(cells.slice(cell + 1));
			default:
				return rangeNumbers(table, name);
		}
	};
}

/**
 * The table references of formulas in `blocks`' tables, by paragraph: undefined for a paragraph
 * outside a table, whose formula can only use numbers. Nested tables are their own tables.
 */
export function formulaTableReferences(
	blocks: readonly Block[],
): (paragraph: Paragraph) => FormulaReferences | undefined {
	const found = new Map<string, CellAt>();
	const visit = (items: readonly Block[]) => {
		for (const block of items) {
			if (block.type !== 'table') continue;
			block.rows.forEach((row, r) =>
				row.forEach((cell, c) => {
					const at = { table: block, row: r, cell: c };
					for (const paragraph of cell.paragraphs) found.set(paragraph.id, at);
					for (const item of cell.sourceBlocks ?? [])
						if (item.type === 'paragraph') found.set(item.id, at);
					visit(cell.sourceBlocks ?? []);
				}),
			);
		}
	};
	visit(blocks);
	const bookmarks = bookmarkNumbers(blocks);
	return (paragraph) => {
		const at = found.get(paragraph.id);
		const cells = at && referencesAt(at);
		return (name) => cells?.(name) ?? bookmarks(name);
	};
}

/** The first number in `text`, as a formula reads a bookmark's text (`Total 5300 here` is 5300). */
const FIRST_NUMBER = /-?(?:\d[\d,]*(?:\.\d*)?|\.\d+)/u;

/**
 * A formula's bookmark references: the first number in the text of the paragraph a bookmark
 * starts in (bookmark ranges are not modelled finer than that), by name as Word matches it.
 */
function bookmarkNumbers(blocks: readonly Block[]): FormulaReferences {
	let numbers: Map<string, number> | undefined;
	return (name) => {
		if (!numbers) {
			numbers = new Map();
			const visit = (items: readonly Block[]) => {
				for (const block of items)
					if (block.type === 'paragraph') {
						const match = block.bookmarks?.length && FIRST_NUMBER.exec(paragraphText(block));
						if (match)
							for (const bookmark of block.bookmarks!)
								numbers!.set(bookmark.toUpperCase(), Number(match[0].replace(/,/g, '')));
					} else
						for (const row of block.rows)
							for (const cell of row) visit(cell.sourceBlocks ?? cell.paragraphs);
			};
			visit(blocks);
		}
		const value = numbers.get(name.toUpperCase());
		return value === undefined ? undefined : [value];
	};
}
