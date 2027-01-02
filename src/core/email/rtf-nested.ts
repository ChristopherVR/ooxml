// The tables within the cells of an RTF table. A paragraph says how deep it stands (`\itap`), cells
// and rows end with `\nestcell` and `\nestrow`, and a row's format follows its text, in a group of
// its own (`\nesttableprops`).

import { RtfFrame, type RtfParagraph } from './rtf-paragraph';
import {
	MAX_ROW_CELLS,
	MAX_TABLE_ROWS,
	rtfTableHtml,
	type RtfCell,
	type RtfRowFormat,
} from './rtf-table';

/** A table deeper than this joins the one above it: mail readers bound the depth of elements. */
export const MAX_TABLE_DEPTH = 8;

interface Level {
	depth: number;
	rows: RtfCell[][];
	/** The finished cells of the row, and the paragraphs of the one being read. */
	cells: string[];
	cell: string[];
	frame: RtfFrame;
}

export class RtfNestedTables {
	/** The open tables, each in the cell being read of the one before it. */
	readonly #levels: Level[] = [];
	/** `outer` takes the HTML of a finished table in the cell of the outermost one. */
	constructor(readonly outer: (html: string) => void) {}

	/** The depth of the innermost open table, or that of the first nested one. */
	get depth(): number {
		return this.#levels.at(-1)?.depth ?? 2;
	}

	#level(depth: number): Level {
		this.close(depth);
		let level = this.#levels.at(-1);
		if (level?.depth !== depth) {
			this.#add(this.#levels.length, '');
			level = { depth, rows: [], cells: [], cell: [], frame: new RtfFrame() };
			this.#levels.push(level);
		}
		return level;
	}

	/** Puts HTML into the cell that holds the table at `index`, after the frame that it ends. */
	#add(index: number, html: string): void {
		const parent = this.#levels[index - 1];
		if (parent) parent.cell.push(parent.frame.end() + html);
		else this.outer(html);
	}

	/** Ends a paragraph of the table at `depth`. */
	paragraph(depth: number, para: RtfParagraph, html: string): void {
		const level = this.#level(depth);
		level.cell.push(level.frame.add(para, html));
	}

	/** Ends a cell, whose last paragraph is `html`: an empty cell holds a blank line. */
	cell(depth: number, para: RtfParagraph, html: string): void {
		const level = this.#level(depth);
		if (html || !level.cell.length) level.cell.push(level.frame.add(para, html || '&nbsp;'));
		// The last cell allowed also takes the text of the ones after it.
		if (level.cells.length < MAX_ROW_CELLS - 1) this.#endCell(level);
	}

	#endCell(level: Level): void {
		level.cell.push(level.frame.end());
		level.cells.push(level.cell.join(''));
		level.cell = [];
	}

	/** Ends a row of the innermost table, whose cells `format` describes. */
	row(format?: RtfRowFormat): void {
		const level = this.#levels.at(-1);
		if (!level) return;
		if (level.cell.length) this.#endCell(level);
		if (!level.cells.length) return;
		level.rows.push(level.cells.map((html, index) => ({ html, format: format?.cells[index] })));
		level.cells = [];
		if (level.rows.length < MAX_TABLE_ROWS) return;
		this.#add(this.#levels.length - 1, rtfTableHtml(level.rows));
		level.rows = [];
	}

	/** Ends the tables deeper than `depth`, also within a row. */
	close(depth = 1): void {
		while (this.#levels.length && this.depth > depth) {
			this.row();
			const { rows } = this.#levels.at(-1)!;
			this.#add(this.#levels.length - 1, rtfTableHtml(rows));
			this.#levels.pop();
		}
	}
}
