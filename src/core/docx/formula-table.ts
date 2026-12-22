// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The table references of a Word `=` formula field (ECMA-376 Part 1, 17.16.3, "= (Formula)"):
// ABOVE, BELOW, LEFT and RIGHT, which take the numbers next to the field's cell up to the first
// cell without one, and A1-style cell references and ranges (columns by letter, rows from 1).
// It imports nothing at run time: Update Field loads it (`loadFormulaTableReferences`).
import type { Block, Paragraph, Table, TableCell } from './model';

/**
 * What a formula learns about the cells it reads: Word shows the result in the number format of
 * those cells when the field has no `\#` picture (Word 16.0.20625: `$5` + `$7.25` is `$12.25`,
 * `1,000` + `2` is `1,002`), and shows an error for a name that is no bookmark.
 */
export interface FormulaReadings {
	/** A number the formula read had a dollar sign. */
	currency?: boolean;
	/** A number the formula read had comma digit grouping. */
	grouping?: boolean;
	/** Writes a result without a `\#` picture in the format of the cells read. */
	text?: (value: number) => string;
	/** Word's error for the first name that is no bookmark nor table reference. */
	missing?: string | undefined;
}

/**
 * A result in the number format of the cells it read, as Word 16.0.20625 shows it: a dollar
 * sign gives `$#,##0.00;($#,##0.00)` (more decimals when the result has up to four), digit
 * grouping gives grouping.
 */
function readNumberText(value: number, seen: FormulaReadings): string {
	const plain = String(Math.abs(value));
	if (/e/i.test(plain)) return String(value);
	const places = plain.split('.')[1]?.length ?? 0;
	const decimals = Math.max(seen.currency ? 2 : 0, places > 4 ? 2 : places);
	const [whole = '0', fraction] = Math.abs(value).toFixed(decimals).split('.');
	const grouped = whole.replace(/\B(?=(\d{3})+$)/g, ',');
	const number = fraction ? `${grouped}.${fraction}` : grouped;
	if (seen.currency) return value < 0 ? `($${number})` : `$${number}`;
	return value < 0 ? `-${number}` : number;
}

/**
 * Resolves a reference of a formula to its numbers; undefined for a name it does not know. A
 * resolver notes the format of the cells it reads, and a name that no bookmark has, in `seen`.
 */
export type FormulaReferences = (name: string, seen?: FormulaReadings) => number[] | undefined;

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

/** Notes the number format of a cell's text in `seen`. */
function noteFormat(text: string, seen: FormulaReadings | undefined) {
	if (!seen) return;
	const match = LEADING_NUMBER.exec(text.trim());
	if (!match) return;
	if (/^[-+(]?\$/.test(text.trim())) seen.currency = true;
	if (/\d,\d{3}/.test(match[3]!)) seen.grouping = true;
	if (seen.currency || seen.grouping) seen.text ??= (value) => readNumberText(value, seen);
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
function adjacentNumbers(
	cells: readonly (TableCell | undefined)[],
	seen?: FormulaReadings,
): number[] {
	const numbers: number[] = [];
	for (const cell of cells) {
		if (!cell) break;
		// A vertically merged continuation belongs to the cell it continues.
		if (cell.verticalMerge === 'continue') continue;
		const text = cellText(cell);
		const value = cellNumber(text);
		if (value === undefined) break;
		noteFormat(text, seen);
		numbers.push(value);
	}
	return numbers;
}

const CELL_RANGE = /^([A-Z]{1,2})(\d{1,4})(?::([A-Z]{1,2})(\d{1,4}))?$/;

const columnIndex = (letters: string) =>
	[...letters].reduce((total, letter) => total * 26 + letter.charCodeAt(0) - 64, 0) - 1;

/** The numbers an A1-style reference or range names in `table`. */
function rangeNumbers(table: Table, name: string, seen?: FormulaReadings): number[] | undefined {
	const match = CELL_RANGE.exec(name);
	if (!match) return undefined;
	const [c0, r0] = [columnIndex(match[1]!), Number(match[2]) - 1];
	const [c1, r1] = match[3] ? [columnIndex(match[3]), Number(match[4]) - 1] : [c0, r0];
	const numbers: number[] = [];
	for (let r = Math.min(r0, r1); r <= Math.max(r0, r1); r++)
		for (let c = Math.min(c0, c1); c <= Math.max(c0, c1); c++) {
			const cell = table.rows[r]?.[c];
			const text = cell ? cellText(cell) : '';
			const value = cell && cellNumber(text);
			if (value === undefined) continue;
			noteFormat(text, seen);
			numbers.push(value);
		}
	return numbers;
}

function referencesAt({ table, row, cell }: CellAt): FormulaReferences {
	const cells = table.rows[row]!;
	const column = gridStarts(cells)[cell]!;
	return (name, seen) => {
		switch (name) {
			case 'ABOVE':
				return adjacentNumbers(
					table.rows
						.slice(0, row)
						.reverse()
						.map((other) => cellInColumn(other, column)),
					seen,
				);
			case 'BELOW':
				return adjacentNumbers(
					table.rows.slice(row + 1).map((other) => cellInColumn(other, column)),
					seen,
				);
			case 'LEFT':
				return adjacentNumbers(cells.slice(0, cell).reverse(), seen);
			case 'RIGHT':
				return adjacentNumbers(cells.slice(cell + 1), seen);
			default:
				return rangeNumbers(table, name, seen);
		}
	};
}

/**
 * The table references of formulas in `blocks`' tables, by paragraph: undefined for a paragraph
 * outside a table, whose formula can only use numbers. Nested tables are their own tables.
 */
export function formulaTableReferences(
	blocks: readonly Block[],
	knownBookmarks?: ReadonlySet<string>,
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
	const bookmarks = bookmarkNumbers(blocks, knownBookmarks);
	return (paragraph) => {
		const at = found.get(paragraph.id);
		const cells = at && referencesAt(at);
		return (name, seen) => cells?.(name, seen) ?? bookmarks(name, seen);
	};
}

const RESERVED = /^(?:ABOVE|BELOW|LEFT|RIGHT)$|^[A-Z]{1,2}\d{1,4}(?::[A-Z]{1,2}\d{1,4})?$/i;

/** The first number in `text`, as a formula reads a bookmark's text (`Total 5300 here` is 5300). */
const FIRST_NUMBER = /-?(?:\d[\d,]*(?:\.\d*)?|\.\d+)/u;

export function firstNumber(text: string): number | undefined {
	const match = FIRST_NUMBER.exec(text);
	return match ? Number(match[0].replace(/,/g, '')) : undefined;
}

/**
 * A formula's bookmark references: the first number in the text of the paragraph a bookmark
 * starts in (bookmark ranges are not modelled finer than that), by name as Word matches it.
 */
function bookmarkNumbers(
	blocks: readonly Block[],
	knownBookmarks?: ReadonlySet<string>,
): FormulaReferences {
	let numbers: Map<string, number> | undefined;
	let names: Set<string> | undefined;
	return (name, seen) => {
		if (!numbers) {
			numbers = new Map();
			names = new Set(knownBookmarks);
			const visit = (items: readonly Block[]) => {
				for (const block of items)
					if (block.type === 'paragraph') {
						for (const bookmark of block.bookmarks ?? []) names!.add(bookmark.toLowerCase());
						const value = block.bookmarks?.length ? firstNumber(paragraphText(block)) : undefined;
						if (value !== undefined)
							for (const bookmark of block.bookmarks!) numbers!.set(bookmark.toUpperCase(), value);
					} else
						for (const row of block.rows)
							for (const cell of row) visit(cell.sourceBlocks ?? cell.paragraphs);
			};
			visit(blocks);
		}
		const value = numbers.get(name.toUpperCase());
		// A name no bookmark has is an error in Word, shown in capitals (measured, Word 16.0.20625).
		// Table words and cell names outside a table are not bookmark names, so they stay unread.
		if (value === undefined && seen && !names!.has(name.toLowerCase()) && !RESERVED.test(name))
			seen.missing ??= `!Undefined Bookmark, ${name.toUpperCase()}`;
		return value === undefined ? undefined : [value];
	};
}
