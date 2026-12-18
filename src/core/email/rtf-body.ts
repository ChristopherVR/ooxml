// The body an RTF message body stands for: the HTML or plain text it encapsulates ([MS-OXRTFEX]
// `\fromhtml1` / `\fromtext`), or for ordinary RTF its plain text and its formatting as simple
// HTML (`rtf-html`). The RTF tokenizer is Word's (`docx/load/rtf-syntax`), which bounds the token
// count and the group depth.

import { parseRtf, type RtfGroup, type RtfToken } from '../docx/load/rtf-syntax';
import { codePageLabel } from './charsets';
import {
	rtfParagraphCss,
	rtfRunCss,
	RtfHtmlOut,
	RtfStyles,
	type RtfParagraph,
	type RtfRun,
} from './rtf-html';

/** Font charsets (`\fcharsetN`) to Windows code pages. */
const CHARSET_PAGES: Readonly<Record<number, number>> = {
	77: 10000,
	128: 932,
	129: 949,
	134: 936,
	136: 950,
	161: 1253,
	162: 1254,
	163: 1258,
	177: 1255,
	178: 1256,
	186: 1257,
	204: 1251,
	222: 874,
	238: 1250,
	254: 437,
	255: 850,
};

/** Destinations whose text is never body text. */
const SKIPPED = new Set([
	'colortbl',
	'stylesheet',
	'info',
	'pict',
	'object',
	'objdata',
	'header',
	'headerl',
	'headerr',
	'headerf',
	'footer',
	'footerl',
	'footerr',
	'footerf',
	'listtable',
	'listoverridetable',
	'rsidtbl',
	'generator',
	'xmlnstbl',
	'themedata',
	'colorschememapping',
	'latentstyles',
	'datastore',
	'filetbl',
	'revtbl',
	'pgdsctbl',
	'fldinst',
	'pn',
	'mhtmltag',
	'htmlbase',
	'nonshppict',
]);

const SYMBOLS: Readonly<Record<string, string>> = {
	lquote: String.fromCharCode(0x2018),
	rquote: String.fromCharCode(0x2019),
	ldblquote: String.fromCharCode(0x201c),
	rdblquote: String.fromCharCode(0x201d),
	bullet: String.fromCharCode(0x2022),
	endash: String.fromCharCode(0x2013),
	emdash: String.fromCharCode(0x2014),
	enspace: String.fromCharCode(0x2002),
	emspace: String.fromCharCode(0x2003),
	'~': String.fromCharCode(0x00a0),
	_: String.fromCharCode(0x2011),
};

interface State {
	/** `\htmlrtf` is on: the RTF-only rendition of the encapsulated content, not output. */
	suppress: boolean;
	page: number;
	uc: number;
	/** The character and paragraph formatting of ordinary RTF. */
	run: RtfRun;
	para: RtfParagraph;
}

const decoderFor = (page: number) => {
	try {
		return new TextDecoder(codePageLabel(page) ?? 'windows-1252');
	} catch {
		return new TextDecoder('windows-1252');
	}
};

class Writer {
	readonly #parts: string[] = [];
	#bytes: number[] = [];
	#page = 1252;
	/** The run style of the pending bytes, for `html`. */
	#css = '';
	skip = 0;
	constructor(
		readonly fonts: Map<number, number>,
		readonly html?: RtfHtmlOut,
	) {}
	bytes(text: string, page: number, css = ''): void {
		if (page !== this.#page || css !== this.#css) this.flush();
		this.#page = page;
		this.#css = css;
		for (let i = 0; i < text.length; i++) {
			if (this.skip > 0) {
				this.skip--;
				continue;
			}
			this.#bytes.push(text.charCodeAt(i) & 0xff);
			if (this.#bytes.length >= 65536) this.flush();
		}
	}
	text(text: string, css = ''): void {
		this.flush();
		this.#parts.push(text);
		this.html?.run(text, css);
	}
	paragraph(css: string): void {
		this.flush();
		this.#parts.push('\n');
		this.html?.paragraph(css);
	}
	table(word: 'trowd' | 'cell' | 'row', css: string): void {
		this.flush();
		if (word !== 'trowd') this.#parts.push(word === 'cell' ? '\t' : '\n');
		this.html?.[word](css);
	}
	flush(): void {
		if (!this.#bytes.length) return;
		const text = decoderFor(this.#page).decode(Uint8Array.from(this.#bytes));
		this.#parts.push(text);
		this.html?.run(text, this.#css);
		this.#bytes = [];
	}
	result(): string {
		this.flush();
		return this.#parts.join('');
	}
}

const controlWord = (token: RtfToken | undefined) =>
	token?.kind === 'control' ? token.word : undefined;

/** The destination word of a group, with whether it was marked ignorable (`\*`). */
function destinationOf(group: RtfGroup): { word?: string; starred: boolean } {
	const first = controlWord(group.items[0]);
	if (first === '*') {
		const word = controlWord(group.items[1]);
		return { ...(word && { word }), starred: true };
	}
	return { ...(first && { word: first }), starred: false };
}

function readFonts(group: RtfGroup, defaultPage: number, fonts: Map<number, number>): void {
	let font: number | undefined;
	const visit = (items: readonly RtfToken[]) => {
		for (const item of items) {
			if (item.kind === 'group') visit(item.items);
			else if (item.kind !== 'control') continue;
			else if (item.word === 'f' && item.value !== undefined) font = item.value;
			else if (font === undefined) continue;
			else if (item.word === 'fcharset')
				fonts.set(font, CHARSET_PAGES[item.value ?? 0] ?? defaultPage);
			else if (item.word === 'cpg' && item.value) fonts.set(font, item.value);
		}
	};
	visit(group.items);
}

export interface RtfBody {
	/** The encapsulated HTML, or ordinary RTF's formatting as simple HTML. */
	html?: string;
	text?: string;
}

/** The HTML or plain text an RTF body carries. Throws when the bytes are not RTF. */
export function rtfBody(bytes: Uint8Array): RtfBody {
	const root = parseRtf(bytes);
	let mode: 'html' | 'text' | 'rtf' = 'rtf';
	let page = 1252;
	for (const item of root.items) {
		if (item.kind === 'group') continue;
		if (item.kind !== 'control') break;
		if (item.word === 'fromhtml') mode = 'html';
		else if (item.word === 'fromtext') mode = 'text';
		else if (item.word === 'ansicpg' && item.value) page = item.value;
	}
	const fonts = new Map<number, number>();
	let formatting: RtfStyles | undefined;
	if (mode === 'rtf') {
		const decoder = decoderFor(page);
		const decode = (raw: string) =>
			decoder.decode(Uint8Array.from(raw, (char) => char.charCodeAt(0) & 0xff));
		formatting = new RtfStyles(root, decode);
	}
	const html = formatting && new RtfHtmlOut();
	const writer = new Writer(fonts, html);
	const run = { ...formatting?.defaultRun };
	walk(root, { suppress: false, page, uc: 1, run, para: {} }, writer, mode, page, formatting);
	const output = writer.result();
	if (mode === 'html') return { html: output };
	const text = output.replace(/\r\n?/g, '\n').replace(/\n+$/, '');
	return html ? { text, html: html.result('margin:0') } : { text };
}

function walk(
	group: RtfGroup,
	inherited: State,
	writer: Writer,
	mode: 'html' | 'text' | 'rtf',
	defaultPage: number,
	formatting?: RtfStyles,
): void {
	const state = { ...inherited, run: { ...inherited.run }, para: { ...inherited.para } };
	const css = () => (formatting ? rtfRunCss(state.run) : '');
	const { word, starred } = destinationOf(group);
	if (word === 'fonttbl') return readFonts(group, defaultPage, writer.fonts);
	const htmlTag = mode === 'html' && word === 'htmltag';
	if (htmlTag) state.suppress = false;
	else if (word && (SKIPPED.has(word) || starred)) return;
	for (const item of group.items) {
		if (item.kind === 'group') {
			walk(item, state, writer, mode, defaultPage, formatting);
			continue;
		}
		if (item.kind === 'text') {
			if (!state.suppress && !state.run.hidden) writer.bytes(item.data, state.page, css());
			continue;
		}
		if (item.kind === 'binary') continue;
		const value = item.value;
		switch (item.word) {
			case 'htmlrtf':
				if (mode !== 'rtf') state.suppress = value !== 0;
				break;
			case 'f':
				if (value !== undefined) state.page = writer.fonts.get(value) ?? defaultPage;
				formatting?.apply(item.word, value, state.run, state.para);
				break;
			case 'uc':
				state.uc = Math.max(0, Math.min(value ?? 1, 16));
				break;
			case 'u':
				if (state.suppress || value === undefined) break;
				if (!state.run.hidden)
					writer.text(String.fromCharCode(value < 0 ? value + 65536 : value), css());
				writer.skip = state.uc;
				break;
			case 'line':
				if (!state.suppress) writer.text(mode === 'html' ? '\r\n' : '\n', css());
				break;
			case 'par':
			case 'sect':
			case 'page':
				if (state.suppress) break;
				if (mode === 'html') writer.text('\r\n');
				else writer.paragraph(formatting ? rtfParagraphCss(state.para) : '');
				break;
			case 'trowd':
			case 'cell':
			case 'row':
				if (!state.suppress && mode === 'rtf') writer.table(item.word, rtfParagraphCss(state.para));
				break;
			case 'cellx':
				if (value !== undefined && !state.suppress) writer.html?.cellx(value);
				break;
			case 'tab':
				if (!state.suppress) writer.text('\t', css());
				break;
			case 'plain':
				if (formatting) state.run = { ...formatting.defaultRun };
				break;
			case 'pard':
				state.para = {};
				break;
			default: {
				const symbol = Object.hasOwn(SYMBOLS, item.word) ? SYMBOLS[item.word] : undefined;
				if (symbol && !state.suppress) writer.text(symbol, css());
				else formatting?.apply(item.word, value, state.run, state.para);
			}
		}
	}
	writer.flush();
}
