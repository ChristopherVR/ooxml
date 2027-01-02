// Ordinary RTF message bodies as simple HTML: paragraphs with their alignment, indents, spacing
// and borders, and runs with their weight, slant, underline, strike, size, colour, shading and font.
// Only the control words a mail body uses are read; Word's full RTF reader (`docx/load/rtf`)
// stays out of the mail entry, which every `.eml` reader downloads.

import type { RtfGroup } from '../docx/load/rtf-syntax';
import { RTF_SIDES, RtfBorder } from './rtf-border';
import { MAX_TABLE_DEPTH, RtfNestedTables } from './rtf-nested';
import { RtfFrame, type RtfParagraph } from './rtf-paragraph';
import {
	MAX_ROW_CELLS,
	MAX_TABLE_ROWS,
	RtfRowFormat,
	rtfTableHtml,
	type RtfCell,
} from './rtf-table';

/** A run's formatting, as CSS needs it. */
export interface RtfRun {
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	hidden?: boolean;
	/** Points. */
	size?: number;
	/** `#rrggbb`. */
	color?: string;
	background?: string;
	font?: string;
}

const ALIGN: Readonly<Record<string, RtfParagraph['align'] | null>> = {
	ql: null,
	qc: 'center',
	qr: 'right',
	qj: 'justify',
};
const PARAGRAPH: Readonly<
	Record<string, Exclude<keyof RtfParagraph, 'align' | 'borders' | 'depth'>>
> = {
	li: 'left',
	ri: 'right',
	sb: 'before',
	sa: 'after',
};

/** The top-level destination group `word` of an RTF document. */
const tableOf = (root: RtfGroup, word: string) =>
	root.items.find(
		(item): item is RtfGroup =>
			item.kind === 'group' && item.items[0]?.kind === 'control' && item.items[0].word === word,
	);

/** The font and colour tables of an RTF document, and how control words change formatting. */
export class RtfStyles {
	readonly fonts = new Map<number, string>();
	readonly colors: (string | undefined)[] = [];
	readonly defaultRun: RtfRun = {};
	/** The paragraph border the next words describe. */
	#border: RtfBorder | undefined;
	constructor(root: RtfGroup, decode: (raw: string) => string) {
		// Each font is `\fN ... Name;`, in a group of its own or one after another.
		const fontTable = tableOf(root, 'fonttbl');
		const entries = fontTable?.items.filter((item) => item.kind === 'group') ?? [];
		for (const entry of fontTable ? [fontTable, ...entries] : []) {
			if (entry.kind !== 'group') continue;
			let id: number | undefined;
			let name = '';
			for (const item of entry.items) {
				if (item.kind === 'control' && item.word === 'f') [id, name] = [item.value, ''];
				else if (item.kind === 'text' && id !== undefined && name.length < 256) {
					name += item.data;
					const end = name.indexOf(';');
					if (end < 0) continue;
					const font = decode(name.slice(0, end)).trim();
					if (font && this.fonts.size < 1000) this.fonts.set(id, font);
					id = undefined;
				}
			}
		}
		const deff = root.items.find((item) => item.kind === 'control' && item.word === 'deff');
		const font = this.fonts.get((deff?.kind === 'control' && deff.value) || 0);
		if (font) this.defaultRun.font = font;
		let rgb: number[] = [];
		for (const item of tableOf(root, 'colortbl')?.items ?? []) {
			if (item.kind === 'control') {
				const channel = ['red', 'green', 'blue'].indexOf(item.word);
				if (channel >= 0) rgb[channel] = Math.min(255, Math.max(0, item.value ?? 0));
			} else if (item.kind === 'text')
				for (const char of item.data) {
					if (char !== ';' || this.colors.length >= 1000) continue;
					const hex = (at: number) => (rgb[at] ?? 0).toString(16).padStart(2, '0');
					this.colors.push(rgb.length ? `#${hex(0)}${hex(1)}${hex(2)}` : undefined);
					rgb = [];
				}
		}
	}
	/** Apply a control word; false when it is not formatting. */
	apply(word: string, value: number | undefined, run: RtfRun, para: RtfParagraph): boolean {
		const on = value !== 0;
		const color = this.colors[value ?? 0];
		if (/^(?:brdr(?:[tlbr]|btw)|box)$/.test(word)) {
			const border = (this.#border = new RtfBorder());
			const sides = word === 'box' ? Object.keys(RTF_SIDES) : [word.slice(4)];
			para.borders = {
				...para.borders,
				...Object.fromEntries(sides.map((side) => [side, border])),
			};
		} else if (/^(?:brdrbar|chbrdr|pgbrdr[tlbr])$/.test(word)) this.#border = undefined;
		else if (this.#border?.apply(word, value, color)) return true;
		else if (word in ALIGN) {
			const align = ALIGN[word];
			if (align) para.align = align;
			else delete para.align;
		} else if (word in PARAGRAPH) {
			if (value !== undefined && Math.abs(value) <= 31_680) para[PARAGRAPH[word]!] = value;
		} else if (word === 'itap') para.depth = Math.min(Math.max(value ?? 1, 0), MAX_TABLE_DEPTH);
		else if (word === 'b') run.bold = on;
		else if (word === 'i') run.italic = on;
		else if (word === 'strike' || word === 'striked') run.strike = on;
		else if (word === 'v') run.hidden = on;
		else if (word === 'ulnone') run.underline = false;
		else if (/^ul(?:d|db|dash\w*|hwave|ldash|th\w*|w|wave)?$/.test(word)) run.underline = on;
		else if (word === 'fs') {
			if (value && value > 0 && value <= 3276) run.size = value / 2;
		} else if (word === 'cf') {
			if (color) run.color = color;
			else delete run.color;
		} else if (word === 'cb' || word === 'chcbpat' || word === 'highlight') {
			if (color) run.background = color;
			else delete run.background;
		} else if (word === 'f') {
			const font = this.fonts.get(value ?? 0);
			if (font) run.font = font;
		} else return false;
		return true;
	}
}

/** The CSS of a run's formatting; empty for plain text. */
export function rtfRunCss(run: RtfRun): string {
	const css: string[] = [];
	if (run.bold) css.push('font-weight:bold');
	if (run.italic) css.push('font-style:italic');
	const decoration = [run.underline && 'underline', run.strike && 'line-through'].filter(Boolean);
	if (decoration.length) css.push(`text-decoration:${decoration.join(' ')}`);
	if (run.size) css.push(`font-size:${run.size}pt`);
	if (run.color) css.push(`color:${run.color}`);
	if (run.background) css.push(`background-color:${run.background}`);
	const family = run.font?.replace(/["';{}<>\\]/g, '').trim();
	if (family) css.push(`font-family:'${family.slice(0, 64)}'`);
	return css.join(';');
}

const escapeText = (text: string) =>
	text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** Gathers decoded text by style into HTML paragraphs and tables. */
export class RtfHtmlOut {
	readonly #out: string[] = [];
	#inner: string[] = [];
	/** The style of the open `<span>`, or `undefined` outside one. */
	#css: string | undefined;
	// The cells defined (`\cellx`) for the row being read.
	#format: RtfRowFormat | undefined;
	#cells: RtfCell[] = [];
	#rows: RtfCell[][] = [];
	#cell: string[] = [];
	/** The borders around the last paragraphs of the cell or of the body. */
	readonly #frame = new RtfFrame();
	readonly #nested = new RtfNestedTables((html) => this.#add(this.#frame.end() + html));
	run(text: string, css: string): void {
		if (!text) return;
		if (css !== this.#css) {
			this.#closeSpan();
			if (css) this.#inner.push(`<span style="${css}">`);
			this.#css = css;
		}
		this.#inner.push(escapeText(text).replace(/\t/g, '&emsp;&emsp;').replace(/\n/g, '<br>'));
	}
	/** Markup made by the reader itself, such as a picture. */
	markup(html: string): void {
		this.#closeSpan();
		this.#inner.push(html);
	}
	#closeSpan(): void {
		if (this.#css) this.#inner.push('</span>');
		this.#css = undefined;
	}
	/** What the paragraph being read holds so far. */
	#take(): string {
		this.#closeSpan();
		const inner = this.#inner.join('');
		this.#inner = [];
		return inner;
	}
	/** Put HTML into the cell being read, or after the last table of the body. */
	#add(html: string): void {
		if (this.#format) this.#cell.push(html);
		else this.#out.push(this.#table() + html);
	}
	/** End a paragraph: an empty one is a blank line. */
	paragraph(para: RtfParagraph): void {
		const inner = this.#take() || '&nbsp;';
		const depth = para.depth ?? 1;
		if (depth > 1) return this.#nested.paragraph(depth, para, inner);
		this.#nested.close();
		this.#add(this.#frame.add(para, inner));
	}
	nestcell(para: RtfParagraph): void {
		const depth = para.depth ?? 1;
		this.#nested.cell(depth > 1 ? depth : this.#nested.depth, para, this.#take());
	}
	/** End a row of a table within a cell; `format` defines its cells. */
	nestrow(para: RtfParagraph, format?: RtfRowFormat): void {
		if (this.#inner.length) this.nestcell(para);
		this.#nested.row(format);
	}
	trowd(para: RtfParagraph): void {
		if (this.#inner.length) this.paragraph(para);
		if (!this.#format) {
			this.#nested.close();
			this.#out.push(this.#frame.end());
		}
		this.#format = new RtfRowFormat();
	}
	/** A control word of the row's cell definitions; false when it is not one. */
	define(word: string, value: number | undefined, color: string | undefined): boolean {
		return this.#format?.apply(word, value, color) ?? false;
	}
	cellx(edge: number): void {
		this.#format?.cellx(edge);
	}
	cell(para: RtfParagraph): void {
		// The cell ends whatever its last paragraph says of its depth.
		const last = { ...para, depth: 1 };
		if (!this.#format) return this.paragraph(last);
		this.#nested.close();
		if (this.#inner.length || !this.#cell.length) this.paragraph(last);
		// The last cell allowed also takes the text of the ones after it.
		if (this.#cells.length < MAX_ROW_CELLS - 1) this.#close();
	}
	#close(): void {
		this.#cell.push(this.#frame.end());
		const format = this.#format?.cells[this.#cells.length];
		this.#cells.push({ html: this.#cell.join(''), format });
		this.#cell = [];
	}
	row(para: RtfParagraph): void {
		if (!this.#format) return;
		this.#nested.close();
		if (this.#inner.length) this.paragraph({ ...para, depth: 1 });
		if (this.#cell.length) this.#close();
		this.#rows.push(this.#cells);
		if (this.#rows.length >= MAX_TABLE_ROWS) this.#out.push(this.#table());
		[this.#cells, this.#cell, this.#format] = [[], [], undefined];
	}
	#table(): string {
		const rows = this.#rows;
		this.#rows = [];
		return rtfTableHtml(rows);
	}
	result(): string {
		if (this.#format) this.row({});
		else if (this.#inner.length) this.paragraph({});
		this.#nested.close();
		const rest = this.#table() + this.#frame.end();
		return this.#out.filter(Boolean).join('\n') + rest;
	}
}
