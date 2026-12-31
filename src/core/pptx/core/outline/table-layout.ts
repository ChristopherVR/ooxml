/**
 * Sizes the columns, rows and text of a slide table to its content. Columns take what their text
 * needs, long tables continue on another slide under the same headings.
 *
 * @module outline/table-layout
 */
import { blocksHeight, longestWord, paginate, textWidth } from './fit';

/** Text sizes to try, points. */
const SIZES = [18, 16, 14, 12];
const PAD_X = 24;
const PAD_Y = 20;

/** Left margin of a text column after a column of numbers, which end right at its edge, px. */
export const AFTER_NUMBERS = 40;
export const startsAfterNumbers = (numeric: readonly boolean[], column: number): boolean =>
	!numeric[column] && !!numeric[column - 1];

export interface TableLayout {
	rows: readonly (readonly string[])[];
	size: number;
	columnWidths: number[];
	rowHeights: number[];
	/** Whether each column holds numbers, which line up on the right. */
	numeric: boolean[];
}

/** Cells without their spaces. */
const NUMBER = /^[-+(]?\p{Sc}?[-+]?\d[\d.,]*(?:%|[kKmMbB]n?|x)?\)?$/u;
const EMPTY = /^(?:[-\u2013]|n\/?a)?$/iu;

const bare = (cell: string) => cell.replace(/\s/gu, '');

const padding = (numeric: readonly boolean[], column: number) =>
	PAD_X + (startsAfterNumbers(numeric, column) ? AFTER_NUMBERS - 10 : 0);

function widths(
	rows: TableLayout['rows'],
	size: number,
	total: number,
	numeric: readonly boolean[],
): number[] | undefined {
	const columns = rows[0]!.map((_, c) => {
		let wanted = 0;
		let least = 0;
		for (const [r, row] of rows.entries()) {
			const text = row[c] ?? '';
			wanted = Math.max(wanted, textWidth(text, size, r === 0));
			least = Math.max(least, longestWord(text, size, r === 0));
		}
		const pad = padding(numeric, c);
		return { least: least + pad, wanted: Math.max(wanted, least) + pad };
	});
	const least = columns.reduce((sum, column) => sum + column.least, 0);
	if (least > total) return undefined;
	const wanted = columns.reduce((sum, column) => sum + column.wanted, 0);
	if (wanted <= total) {
		// Share the room left evenly, so short columns do not crowd at one side.
		const extra = (total - wanted) / columns.length;
		return columns.map((column) => column.wanted + extra);
	}
	// Short columns keep to one line and the long ones share what is left.
	const result = columns.map((column) => column.least);
	let open = columns.map((_, c) => c);
	let room = total;
	for (;;) {
		const share = room / open.length;
		const settled = open.filter((c) => {
			const { least: low, wanted: high } = columns[c]!;
			return high <= share || low >= share;
		});
		if (!settled.length) {
			for (const c of open) result[c] = share;
			return result;
		}
		for (const c of settled) {
			const { least: low, wanted: high } = columns[c]!;
			result[c] = low >= share ? low : high;
			room -= result[c]!;
		}
		open = open.filter((c) => !settled.includes(c));
		if (!open.length) return result;
	}
}

function heights(
	rows: TableLayout['rows'],
	size: number,
	columnWidths: number[],
	numeric: readonly boolean[],
): number[] {
	return rows.map((row, r) =>
		Math.max(
			size * 2.4,
			...row.map(
				(text, c) =>
					(blocksHeight(
						[{ text: text || ' ', size, bold: r === 0 }],
						columnWidths[c]! - padding(numeric, c),
					) ?? Infinity) + PAD_Y,
			),
		),
	);
}

const sum = (values: readonly number[]) => values.reduce((total, value) => total + value, 0);

/** The table on as few slides as it needs. */
export function layoutTable(
	rows: readonly (readonly string[])[],
	frame: { width: number; height: number },
	where: string,
): TableLayout[] {
	const numeric = rows[0]!.map((_, c) => {
		const cells = rows.slice(1).map((row) => row[c] ?? '');
		return (
			cells.some((cell) => NUMBER.test(bare(cell))) &&
			cells.every((cell) => NUMBER.test(bare(cell)) || EMPTY.test(bare(cell)))
		);
	});
	let split: TableLayout[] | undefined;
	for (const size of SIZES) {
		const columnWidths = widths(rows, size, frame.width, numeric);
		if (!columnWidths) continue;
		const rowHeights = heights(rows, size, columnWidths, numeric);
		const total = sum(rowHeights);
		if (total <= frame.height) {
			// Let short tables breathe: up to 60 px a row, within the frame.
			const room = Math.min(frame.height / total, 1.35);
			return [
				{
					rows,
					size,
					columnWidths,
					rowHeights: rowHeights.map((height) => Math.max(height, Math.min(height * room, 60))),
					numeric,
				},
			];
		}
		// Splitting keeps larger text than squeezing everything in. Prefer 14 pt.
		if (size < 14 && split) break;
		const [head = 0, ...body] = rowHeights;
		if (body.some((height) => head + height > frame.height)) continue;
		const pages = paginate(body, frame.height - head);
		if (split && split.length <= pages.length) continue;
		split = pages.map((page) => ({
			rows: [rows[0]!, ...page.map((r) => rows[r + 1]!)],
			size,
			columnWidths,
			rowHeights: [head, ...page.map((r) => body[r]!)],
			numeric,
		}));
	}
	if (!split)
		throw new Error(`The table on ${where} does not fit. Use fewer columns or shorter cells`);
	return split;
}
