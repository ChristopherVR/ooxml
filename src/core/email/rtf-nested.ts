// The tables within the cells of an RTF table. A paragraph says how deep it stands (`\itap`), cells
// and rows end with `\nestcell` and `\nestrow`, and a row's format follows its text, in a group of
// its own (`\nesttableprops`).

import type { RtfParagraph } from './rtf-paragraph';
import { RtfTable, type RtfRowFormat } from './rtf-table';

/** A table deeper than this joins the one above it: mail readers bound the depth of elements. */
export const MAX_TABLE_DEPTH = 8;

interface Level {
	depth: number;
	table: RtfTable;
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

	#table(depth: number): RtfTable {
		this.close(depth);
		let level = this.#levels.at(-1);
		if (level?.depth !== depth) {
			level = { depth, table: new RtfTable() };
			this.#levels.push(level);
			this.#add('');
		}
		return level.table;
	}

	/** Puts HTML into the cell that holds the innermost table, after the frame that it ends. */
	#add(html: string): void {
		const parent = this.#levels.at(-2)?.table;
		if (parent) parent.add(parent.frame.end() + html);
		else this.outer(html);
	}

	/** Ends a paragraph of the table at `depth`. */
	paragraph(depth: number, para: RtfParagraph, html: string): void {
		const table = this.#table(depth);
		table.add(table.frame.add(para, html));
	}

	/** Ends a cell, whose last paragraph is `html`. */
	cell(depth: number, para: RtfParagraph, html: string): void {
		this.#table(depth).cell(para, html);
	}

	/** Ends a row of the innermost table, whose cells `format` describes. */
	row(format?: RtfRowFormat): void {
		const level = this.#levels.at(-1);
		if (level) this.#add(level.table.row(format));
	}

	/** Ends the tables deeper than `depth`, also within a row. */
	close(depth = 1): void {
		while (this.#levels.length && this.depth > depth) {
			this.row();
			this.#add(this.#levels.at(-1)!.table.html());
			this.#levels.pop();
		}
	}
}
