// The rows of an RTF table (`\trowd`, `\cellx`, `\cell`, `\row`) as an HTML table: each row gives its
// cells' right edges, borders, shading and merging, and the edges of all rows make the columns a
// cell spans.

import { RTF_SIDE_NAMES, RtfBorder, type RtfSide } from './rtf-border';

/** Cells in a row; the text of any more joins the last one. */
export const MAX_ROW_CELLS = 64;
/** Rows in one table; the rest go on in a table below it. */
export const MAX_TABLE_ROWS = 2048;
const MAX_GRID = 100;
/** Edges closer than this (twips) are one column edge. */
const SNAP = 15;
const BLANK = /^(?:<p[^>]*>&nbsp;<\/p>)*$/;

const points = (twips: number) => `${Math.round(twips / 2) / 10}pt`;

interface CellFormat {
	left: number;
	right: number;
	/** One value for each CSS property, however often the row sets it. */
	css: Map<string, string>;
	/** The sides the cell gives a line or none; the row's borders (`\trbrdr`) are for the others. */
	own: Set<string>;
	row: ReadonlyMap<string, RtfBorder>;
	/** `\clmgf` or `\clmrg`, and `\clvmgf` or `\clvmrg`: the first cell of a merge, or one after it. */
	across?: 'first' | 'next';
	down?: 'first' | 'next';
}

export interface RtfCell {
	html: string;
	format?: CellFormat | undefined;
}

/** The cell definitions of one row, read from the control words before its text. */
export class RtfRowFormat {
	readonly cells: CellFormat[] = [];
	#left = 0;
	#merge: Pick<CellFormat, 'across' | 'down'> = {};
	#css = new Map<string, string>();
	/** By their letter, those of the row with `h` and `v` for the lines between its cells. */
	#borders = new Map<string, RtfBorder>();
	readonly #row = new Map<string, RtfBorder>();
	#border: RtfBorder | undefined;
	/** Take in a control word; false when it does not define a cell. */
	apply(word: string, value: number | undefined, color: string | undefined): boolean {
		const side = /^(cl|tr)brdr([tlbrhv])$/.exec(word);
		if (side) {
			this.#border = new RtfBorder();
			(side[1] === 'cl' ? this.#borders : this.#row).set(side[2]!, this.#border);
		} else if (/^(?:(?:pg)?brdr(?:[tlbr]|btw|bar)|chbrdr|box)$/.test(word)) {
			// A paragraph's border: what describes it is not the cell's.
			this.#border = undefined;
			return false;
		} else if (word === 'trleft') this.#left = value ?? 0;
		else if (word === 'clmgf' || word === 'clmrg')
			this.#merge.across = word === 'clmgf' ? 'first' : 'next';
		else if (word === 'clvmgf' || word === 'clvmrg')
			this.#merge.down = word === 'clvmgf' ? 'first' : 'next';
		else if (word === 'clcbpat') {
			if (color) this.#css.set('background-color', color);
		} else if (/^clvertal[tcb]$/.test(word))
			this.#css.set(
				'vertical-align',
				{ t: 'top', c: 'middle', b: 'bottom' }[word.slice(-1)] ?? 'top',
			);
		else return this.#border?.apply(word, value, color) ?? false;
		return true;
	}
	cellx(right: number): void {
		if (this.cells.length >= MAX_ROW_CELLS) return;
		const css = this.#css;
		const own = new Set<string>();
		for (const [side, name] of RTF_SIDE_NAMES) {
			const border = this.#borders.get(side);
			if (border?.style) own.add(side);
			if (border?.css) css.set(`border-${name}`, border.css);
		}
		const left = this.cells.at(-1)?.right ?? this.#left;
		this.cells.push({ left, right, css, own, row: this.#row, ...this.#merge });
		this.#merge = {};
		this.#css = new Map();
		this.#borders = new Map();
		this.#border = undefined;
	}
}

/** The column edges of a table, or none when its rows have too many different ones. */
function columnEdges(rows: readonly (readonly RtfCell[])[]): number[] {
	const all = new Set<number>();
	for (const row of rows)
		for (const { format } of row) {
			if (format) all.add(format.left).add(format.right);
			if (all.size > MAX_GRID * 4) return [];
		}
	const edges: number[] = [];
	for (const edge of [...all].sort((a, b) => a - b))
		if (!edges.length || edge - edges.at(-1)! >= SNAP) edges.push(edge);
	return edges.length > MAX_GRID ? [] : edges;
}

/** Give the cells the borders of their rows: the outer ones at the table's edge, else the inner. */
function rowBorders(rows: readonly (readonly RtfCell[])[]): void {
	rows.forEach((row, index) =>
		row.forEach(({ format }, column) => {
			if (!format?.row.size) return;
			const from: Record<RtfSide, string> = {
				t: index ? 'h' : 't',
				r: column < row.length - 1 ? 'v' : 'r',
				b: index < rows.length - 1 ? 'h' : 'b',
				l: column ? 'v' : 'l',
			};
			for (const [side, name] of RTF_SIDE_NAMES) {
				const css = format.own.has(side) ? undefined : format.row.get(from[side])?.css;
				if (css) format.css.set(`border-${name}`, css);
			}
		}),
	);
}

/** The rows as an HTML table; the text of a cell merged into another joins it. */
export function rtfTableHtml(rows: readonly (readonly RtfCell[])[]): string {
	if (!rows.length) return '';
	rowBorders(rows);
	const edges = columnEdges(rows);
	const column = (at: number) => {
		const next = edges.findIndex((edge) => edge > at);
		return next < 0 ? edges.length - 1 : next - 1;
	};
	interface Placed {
		/** The text of the cell and of those merged into it, and whether all of it is blank. */
		html: string[];
		blank: boolean;
		format?: CellFormat | undefined;
		right: number;
		rows: number;
		columns: number;
	}
	/** The first cell of each vertical merge that is still open, by its column. */
	const open = new Map<number, Placed>();
	const join = (cell: Placed, { html, blank }: Pick<Placed, 'html' | 'blank'>) => {
		if (blank) return;
		if (cell.blank) cell.html = [];
		for (const piece of html) cell.html.push(piece);
		cell.blank = false;
	};
	/** The last cell of a merge draws its far border. */
	const edge = ({ format }: Placed, last: CellFormat, side: string) => {
		if (!format) return;
		const border = last.css.get(`border-${side}`);
		if (border) format.css.set(`border-${side}`, border);
		else format.css.delete(`border-${side}`);
	};
	let bordered = false;
	const placedRows = rows.map((row) => {
		const merged: Placed[] = [];
		for (const { html, format } of row) {
			const text = { html: [html], blank: BLANK.test(html) };
			const last = merged.at(-1);
			if (format?.across === 'next' && last) {
				join(last, text);
				last.right = Math.max(last.right, format.right);
				edge(last, format, 'right');
			} else merged.push({ ...text, format, right: format?.right ?? 0, rows: 1, columns: 1 });
		}
		const placed: Placed[] = [];
		let at = 0;
		for (const cell of merged) {
			const { format } = cell;
			if (format && RTF_SIDE_NAMES.some(([, name]) => format.css.has(`border-${name}`)))
				bordered = true;
			if (!format || !edges.length || cell.right <= format.left) {
				placed.push(cell);
				continue;
			}
			const from = column(format.left);
			const to = Math.max(column(cell.right), from + 1);
			cell.columns = to - from;
			const above = open.get(from);
			if (format.down === 'next' && above?.columns === cell.columns) {
				above.rows++;
				join(above, cell);
				edge(above, format, 'bottom');
				at = to;
				continue;
			}
			open.delete(from);
			if (format.down === 'first') open.set(from, cell);
			// A row that starts further in than the table does.
			if (!at && from) placed.push({ html: [], blank: true, right: 0, rows: 1, columns: from });
			at = to;
			placed.push(cell);
		}
		return placed;
	});
	const html = placedRows.map(
		(row) =>
			`<tr>${row
				.map(({ html: content, format, right, rows: down, columns }) => {
					const width = format ? right - format.left : 0;
					const css = Array.from(format?.css ?? [], ([property, value]) => `${property}:${value}`);
					if (width > 0) css.unshift(`width:${points(width)}`);
					if (down > 1 && !format?.css.has('vertical-align')) css.push('vertical-align:top');
					const spans = `${columns > 1 ? ` colspan="${columns}"` : ''}${down > 1 ? ` rowspan="${down}"` : ''}`;
					return `<td${spans}${css.length ? ` style="${css.join(';')}"` : ''}>${content.join('')}</td>`;
				})
				.join('')}</tr>`,
	);
	return `<table${bordered ? ' style="border-collapse:collapse"' : ''}>${html.join('')}</table>\n`;
}
