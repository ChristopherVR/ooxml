// The rows of an RTF table (`\trowd`, `\cellx`, `\cell`, `\row`) as an HTML table: each row gives its
// cells' right edges, borders, shading and merging, and the edges of all rows make the columns a
// cell spans.

const MAX_GRID = 100;
/** Edges closer than this (twips) are one column edge. */
const SNAP = 15;
const SIDES = ['top', 'left', 'bottom', 'right'];
const BLANK = /^(?:<p[^>]*>&nbsp;<\/p>)*$/;

const points = (twips: number) => `${Math.round(twips / 2) / 10}pt`;

interface CellFormat {
	left: number;
	right: number;
	/** One value for each CSS property, however often the row sets it. */
	css: Map<string, string>;
	/** `\clmgf` or `\clmrg`, and `\clvmgf` or `\clvmrg`: the first cell of a merge, or one after it. */
	across?: 'first' | 'next';
	down?: 'first' | 'next';
}

export interface RtfCell {
	html: string;
	format?: CellFormat | undefined;
}

interface Border {
	style?: string;
	width: number;
	color: string;
}

/** The cell definitions of one row, read from the control words before its text. */
export class RtfRowFormat {
	readonly cells: CellFormat[] = [];
	#left = 0;
	#merge: Pick<CellFormat, 'across' | 'down'> = {};
	#css = new Map<string, string>();
	#borders: (Border | undefined)[] = [];
	#border: Border | undefined;
	/** Take in a control word; false when it does not define a cell. */
	apply(word: string, value: number | undefined, color: string | undefined): boolean {
		const side = /^clbrdr([tlbr])$/.exec(word)?.[1];
		if (side) {
			this.#border = { width: 0.5, color: '#000000' };
			this.#borders['tlbr'.indexOf(side)] = this.#border;
		} else if (/^(?:tr|pg)?brdr(?:[tlbrhv]|btw|bar)$/.test(word)) this.#border = undefined;
		else if (word === 'trleft') this.#left = value ?? 0;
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
		else if (this.#border && word === 'brdrw')
			this.#border.width = Math.min(Math.max(value ?? 0, 0), 255) / 20;
		else if (this.#border && word === 'brdrcf') this.#border.color = color ?? '#000000';
		else if (this.#border && /^brdr/.test(word))
			this.#border.style =
				{ brdrdb: 'double', brdrdot: 'dotted', brdrnone: 'none', brdrnil: 'none' }[word] ??
				(word.startsWith('brdrdash') ? 'dashed' : 'solid');
		else return false;
		return true;
	}
	cellx(right: number): void {
		const css = this.#css;
		this.#borders.forEach((border, side) => {
			if (border?.style && border.style !== 'none' && border.width)
				css.set(`border-${SIDES[side]}`, `${border.width}pt ${border.style} ${border.color}`);
		});
		const left = this.cells.at(-1)?.right ?? this.#left;
		this.cells.push({ left, right, css, ...this.#merge });
		this.#merge = {};
		this.#css = new Map();
		this.#borders = [];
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

/** The rows as an HTML table; the text of a cell merged into another joins it. */
export function rtfTableHtml(rows: readonly (readonly RtfCell[])[]): string {
	if (!rows.length) return '';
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
			if (format && SIDES.some((side) => format.css.has(`border-${side}`))) bordered = true;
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
