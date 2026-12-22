// Ordinary RTF message bodies as simple HTML: paragraphs with their alignment, indents and
// spacing, and runs with their weight, slant, underline, strike, size, colour, shading and font.
// Only the control words a mail body uses are read; Word's full RTF reader (`docx/load/rtf`)
// stays out of the mail entry, which every `.eml` reader downloads.

import type { RtfGroup } from '../docx/load/rtf-syntax';
import { RtfRowFormat, rtfTableHtml, type RtfCell } from './rtf-table';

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

/** A paragraph's formatting, in twips. */
export interface RtfParagraph {
	align?: 'center' | 'right' | 'justify';
	left?: number;
	right?: number;
	before?: number;
	after?: number;
}

const ALIGN: Readonly<Record<string, RtfParagraph['align'] | null>> = {
	ql: null,
	qc: 'center',
	qr: 'right',
	qj: 'justify',
};
const PARAGRAPH: Readonly<Record<string, Exclude<keyof RtfParagraph, 'align'>>> = {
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
		if (word in ALIGN) {
			const align = ALIGN[word];
			if (align) para.align = align;
			else delete para.align;
		} else if (word in PARAGRAPH) {
			if (value !== undefined && Math.abs(value) <= 31_680) para[PARAGRAPH[word]!] = value;
		} else if (word === 'b') run.bold = on;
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

const points = (twips: number | undefined) => `${Math.round((twips ?? 0) / 2) / 10}pt`;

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

/** The CSS of a paragraph's formatting, its margins always set (RTF has no default spacing). */
export function rtfParagraphCss(para: RtfParagraph): string {
	const css = [`margin:${points(para.before)} 0 ${points(para.after)}`];
	if (para.align) css.push(`text-align:${para.align}`);
	if (para.left && para.left > 0) css.push(`margin-left:${points(para.left)}`);
	if (para.right && para.right > 0) css.push(`margin-right:${points(para.right)}`);
	return css.join(';').replace(/\b0pt\b/g, '0');
}

const escape = (text: string) =>
	text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

const MAX_CELLS = 64;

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
	run(text: string, css: string): void {
		if (!text) return;
		if (css !== this.#css) {
			this.#closeSpan();
			if (css) this.#inner.push(`<span style="${css}">`);
			this.#css = css;
		}
		this.#inner.push(escape(text).replace(/\t/g, '&emsp;&emsp;').replace(/\n/g, '<br>'));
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
	/** End a paragraph: an empty one is a blank line. */
	paragraph(css: string): void {
		this.#closeSpan();
		const html = `<p style="${css}">${this.#inner.join('') || '&nbsp;'}</p>`;
		this.#inner = [];
		if (this.#format) this.#cell.push(html);
		else this.#out.push(this.#table() + html);
	}
	trowd(css: string): void {
		if (this.#inner.length) this.paragraph(css);
		this.#format = new RtfRowFormat();
	}
	/** A control word of the row's cell definitions; false when it is not one. */
	define(word: string, value: number | undefined, color: string | undefined): boolean {
		return this.#format?.apply(word, value, color) ?? false;
	}
	cellx(edge: number): void {
		if (this.#format && this.#format.cells.length < MAX_CELLS) this.#format.cellx(edge);
	}
	cell(css: string): void {
		if (!this.#format) return this.paragraph(css);
		if (this.#inner.length || !this.#cell.length) this.paragraph(css);
		// The last cell allowed also takes the text of the ones after it.
		if (this.#cells.length < MAX_CELLS - 1) this.#close();
	}
	#close(): void {
		const format = this.#format?.cells[this.#cells.length];
		this.#cells.push({ html: this.#cell.join(''), format });
		this.#cell = [];
	}
	row(css: string): void {
		if (!this.#format) return;
		if (this.#inner.length) this.paragraph(css);
		if (this.#cell.length) this.#close();
		this.#rows.push(this.#cells);
		if (this.#rows.length >= MAX_CELLS * 32) this.#out.push(this.#table());
		[this.#cells, this.#cell, this.#format] = [[], [], undefined];
	}
	#table(): string {
		const rows = this.#rows;
		this.#rows = [];
		return rtfTableHtml(rows);
	}
	result(css: string): string {
		if (this.#format) this.row(css);
		else if (this.#inner.length) this.paragraph(css);
		return this.#out.join('\n') + this.#table();
	}
}
