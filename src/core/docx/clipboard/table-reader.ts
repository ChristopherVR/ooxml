/**
 * Reads the formatting of the tables in clipboard HTML, tag by tag: the style sheet's rules and
 * the element's own attributes, turned into the data attributes of `table-data.ts`.
 */
import type { HtmlToken } from './html-tokens';
import { cellOfCss, fillOf, isMirrored, rowOfCss, tableOfCss, verticalOf } from './table-css';
import type { Css } from './table-css-borders';
import { classesOf, TableRules, textOf, type Around } from './table-rules';
import {
	CELL_DATA,
	ROW_DATA,
	TABLE_DATA,
	type ClipboardCell,
	type ClipboardTable,
} from './table-data';
import { MAX_TABLE_COLUMNS } from '../table-grid';

type OpenTag = Extract<HtmlToken, { kind: 'open' }>;

interface Entry extends Around {
	/** On a table: what its cells need of it. */
	table?: {
		/** Copied from this editor: its own attributes say it all. */
		own: boolean;
		mirrored: boolean;
		line: string | undefined;
		margins: ClipboardTable['cellMargins'];
		fill: string | null | undefined;
	};
	/** On a row, and the section it is in: what its cells take from it. */
	fill?: string | null | undefined;
	vertical?: ClipboardCell['verticalAlign'];
	align?: string;
	/** What the text in it takes from it, and from what is around it in its table. */
	text?: Css;
}

/** The attributes to write for a tag and, on a cell, what its text takes from it. */
interface OpenedTag {
	attrs: Record<string, string | undefined>;
	text?: Css;
}

const READ = /^(?:table|thead|tbody|tfoot|tr|td|th|col|div|center)$/;
const SECTIONS = new Set(['thead', 'tbody', 'tfoot']);
/** Elements in elements that are read; what is nested deeper keeps its text alone. */
const MAX_DEPTH = 400;
export class ClipboardTableReader {
	private readonly stack: Entry[] = [];
	private readonly rules: TableRules;
	/** Tags that may still be read ahead: looking ahead in tables in tables must not add up. */
	private ahead: number;

	constructor(
		html: string,
		private readonly tokens: readonly HtmlToken[],
		/** The document's table style for the class of a table, when it has it. */
		private readonly styleOf?: (className: string) => string | undefined,
	) {
		this.rules = new TableRules(html);
		this.ahead = tokens.length * 4;
	}

	private closeTo(...names: string[]): void {
		for (let at = this.stack.length - 1; at >= 0; at--) {
			const { name } = this.stack[at]!;
			if (names.includes(name)) {
				this.stack.length = at + 1;
				return;
			}
			// A cell or row outside a table stands alone.
			if (name === 'table') return;
		}
	}

	private innermost(is: (entry: Entry) => boolean): Entry | undefined {
		for (let at = this.stack.length - 1; at >= 0; at--)
			if (is(this.stack[at]!)) return this.stack[at];
		return undefined;
	}

	private around<Key extends 'fill' | 'vertical'>(key: Key): Entry[Key] {
		for (let at = this.stack.length - 1; at >= 0; at--) {
			const entry = this.stack[at]!;
			if (entry.name === 'table') return undefined;
			if (entry[key] !== undefined) return entry[key];
		}
		return undefined;
	}

	/** Reads the start tag at `index`; undefined for other tags than those of tables. */
	open(token: OpenTag, index: number): OpenedTag | undefined {
		const { name, attrs } = token;
		if (!READ.test(name) || this.stack.length > MAX_DEPTH) return undefined;
		const classes = classesOf(attrs);
		if (name === 'div' || name === 'center') {
			const align = name === 'center' ? name : (attrs.get('align') ?? '').toLowerCase();
			this.stack.push({ name, classes, align });
			return undefined;
		}
		if (name === 'td' || name === 'th') this.closeTo('tr');
		else if (name === 'tr') this.closeTo('table', ...SECTIONS);
		else if (name !== 'table') this.closeTo('table');
		if (name === 'col') return undefined;
		const table = this.innermost((entry) => Boolean(entry.table))?.table;
		// Of a single row that is copied here, the table is not in the HTML but beside it.
		if (name !== 'table' && (table?.own || attrs.has(ROW_DATA) || attrs.has(CELL_DATA))) {
			this.stack.push({ name, classes });
			return { attrs: {} };
		}
		const css = this.rules.cssOf(this.stack, name, attrs);
		if (name === 'table') return this.table(token, index, css, classes);
		if (SECTIONS.has(name)) {
			const vertical = verticalOf(css, attrs);
			const text = textOf(css, this.stack.at(-1)?.text, attrs.get('align'));
			this.stack.push({ name, classes, fill: fillOf(css, attrs), vertical, text });
			return { attrs: {} };
		}
		const around = new Map(this.stack.at(-1)?.text);
		// A heading cell is bold in a table of normal text, and centred unless that is aligned.
		if (name === 'th') around.delete('font-weight');
		if (around.get('text-align') === 'start') around.delete('text-align');
		const text = textOf(css, around, attrs.get('align'));
		if (name === 'tr') {
			const header = this.stack.at(-1)?.name === 'thead';
			const fill = fillOf(css, attrs);
			const vertical = verticalOf(css, attrs);
			this.stack.push({
				name,
				classes,
				text,
				...(fill !== undefined && { fill }),
				...(vertical && { vertical }),
			});
			const [before, after] = this.leftOut(index);
			const row = {
				...rowOfCss(css, attrs, header),
				...(before && { gridBefore: before }),
				...(after && { gridAfter: after }),
			};
			return { attrs: { style: undefined, [ROW_DATA]: json(row) } };
		}
		const cell = cellOfCss(
			css,
			attrs,
			table ?? { mirrored: false, line: undefined, margins: undefined },
			{ fill: this.around('fill') ?? table?.fill, vertical: this.around('vertical') },
		);
		this.stack.push({ name, classes });
		return { attrs: { style: undefined, [CELL_DATA]: json(cell) }, text };
	}

	/** Whether the tag stands for columns that a row leaves out, which Word writes as a cell. */
	placeholder(token: OpenTag): boolean {
		return (
			(token.name === 'td' || token.name === 'th') &&
			/mso-cell-special\s*:\s*placeholder/i.test(token.attrs.get('style') ?? '')
		);
	}

	close(name: string): void {
		for (let at = this.stack.length - 1; at >= 0; at--) {
			const entry = this.stack[at]!;
			if (entry.name === name) {
				this.stack.length = at;
				return;
			}
			if (entry.name === 'table') return;
		}
	}

	private table(token: OpenTag, index: number, css: Css, classes: readonly string[]): OpenedTag {
		const { attrs } = token;
		const own = attrs.has(TABLE_DATA);
		const align = this.innermost(
			({ align, name }) => Boolean(align) || name === 'td' || name === 'th',
		)?.align;
		const data = own ? {} : tableOfCss(css, attrs, align ?? '');
		const line = Number(attrs.get('border')) > 0 ? (attrs.get('bordercolor') ?? 'auto') : undefined;
		this.stack.push({
			name: 'table',
			classes,
			text: textOf(css),
			table: {
				own,
				mirrored: isMirrored(css, attrs),
				line,
				margins: data.cellMargins,
				fill: fillOf(css, attrs),
			},
		});
		if (own) return { attrs: {} };
		const style = classes.map((each) => this.styleOf?.(each)).find(Boolean);
		if (style) {
			data.style = style;
			// The cells carry the lines and margins that Word drew; the style has the table's own.
			delete data.borders;
		}
		const grid = this.columns(index);
		return {
			attrs: { style: undefined, [TABLE_DATA]: json({ ...data, ...(grid && { grid }) }) },
		};
	}

	/** The widths of the `<col>` elements before the first row. */
	private columns(index: number): number[] | undefined {
		const widths: number[] = [];
		for (let at = index + 1; at < this.tokens.length && this.ahead-- > 0; at++) {
			const token = this.tokens[at]!;
			if (token.kind === 'close' && token.name === 'table') break;
			if (token.kind !== 'open') continue;
			if (token.name === 'tr' || token.name === 'td' || token.name === 'table') break;
			if (token.name !== 'col') continue;
			const css = this.rules.cssOf(this.stack, 'col', token.attrs);
			const { widthTwips = 0 } = cellOfCss(css, token.attrs, NO_TABLE, NO_ROW);
			const span = Math.min(MAX_TABLE_COLUMNS, Number(token.attrs.get('span')) || 1);
			for (let left = span; left > 0 && widths.length < MAX_TABLE_COLUMNS; left--)
				widths.push(widthTwips);
		}
		return widths.some(Boolean) ? widths : undefined;
	}

	/** The columns the row at `index` leaves out before and after its cells. */
	private leftOut(index: number): [before: number, after: number] {
		const out: [number, number] = [0, 0];
		let depth = 0;
		let cells = 0;
		for (let at = index + 1; at < this.tokens.length && this.ahead-- > 0; at++) {
			const token = this.tokens[at]!;
			if (token.kind === 'close') {
				if (token.name === 'table' && --depth < 0) break;
				if (token.name === 'tr' && !depth) break;
			} else if (token.kind === 'open') {
				if (token.name === 'table') depth++;
				else if (depth) continue;
				else if (token.name === 'tr') break;
				else if (this.placeholder(token)) {
					const span = Number(token.attrs.get('colspan')) || 1;
					out[cells ? 1 : 0] = Math.min(MAX_TABLE_COLUMNS, Math.max(1, Math.trunc(span)));
				} else if (token.name === 'td' || token.name === 'th') cells++;
			}
		}
		return out;
	}
}

const NO_TABLE = { mirrored: false, line: undefined, margins: undefined };
const NO_ROW = { fill: undefined, vertical: undefined };

const json = (data: object): string | undefined =>
	Object.keys(data).length ? JSON.stringify(data) : undefined;
