/**
 * The grid of a MathML table.
 *
 * @module math/mathml-table
 */
import type { MathmlElement } from './mathml-tree';

export const MAX_COLUMNS = 64;
/** The cells of all tables of a formula; a short row is filled up, so a few characters make many. */
export const MAX_CELLS = 1024;

export const childElements = ({ children }: MathmlElement): MathmlElement[] =>
	children.filter((child): child is MathmlElement => typeof child === 'object');

/** How many rows or columns a cell takes, at most `limit`. */
function spanOf({ attrs }: MathmlElement, name: string, limit: number): number {
	const span = Number.parseInt(attrs.get(name) ?? '1', 10);
	return span >= 1 ? Math.min(span, limit) : 1;
}

/**
 * The cells of a table by row and column. A matrix of Office Math has no cell that takes more than
 * one place: its content is in the first, and the others are empty.
 */
export function tableRows(element: MathmlElement): (MathmlElement | undefined)[][] {
	const lines = childElements(element);
	if (lines.length > MAX_CELLS) throw new Error('MathML table exceeds the cell limit');
	/** For each column, how many rows from here on a cell above still takes. */
	const taken: number[] = [];
	return lines.map((line, at) => {
		const isRow = line.name === 'mtr' || line.name === 'mlabeledtr';
		const cells = isRow ? childElements(line) : [line];
		// The label of a numbered line is written first and shown beside it.
		if (line.name === 'mlabeledtr') cells.push(...cells.splice(0, 1));
		const row: (MathmlElement | undefined)[] = [];
		for (const cell of cells) {
			while (taken[row.length]) row.push(undefined);
			if (row.length > MAX_COLUMNS) throw new Error('MathML table exceeds the cell limit');
			const columns = spanOf(cell, 'columnspan', MAX_COLUMNS + 1);
			const height = spanOf(cell, 'rowspan', lines.length - at);
			row.push(cell);
			while (taken.length < row.length + columns) taken.push(0);
			for (let column = 0; column < columns; column++) {
				if (column > 0) row.push(undefined);
				taken[row.length - 1] = height;
			}
		}
		while (taken[row.length]) row.push(undefined);
		for (const [column, height] of taken.entries()) if (height) taken[column] = height - 1;
		return row;
	});
}
