// The body an RTF message body stands for: the HTML or plain text it encapsulates ([MS-OXRTFEX]
// `\fromhtml1` / `\fromtext`), or the plain text of ordinary RTF. The RTF tokenizer is Word's
// (`docx/load/rtf-syntax`), which bounds the token count and the group depth.

import { parseRtf, type RtfGroup, type RtfToken } from '../docx/load/rtf-syntax';
import { codePageLabel } from './charsets';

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
}

class Writer {
	readonly #parts: string[] = [];
	#bytes: number[] = [];
	#page = 1252;
	skip = 0;
	constructor(readonly fonts: Map<number, number>) {}
	bytes(text: string, page: number): void {
		if (page !== this.#page) this.flush();
		this.#page = page;
		for (let i = 0; i < text.length; i++) {
			if (this.skip > 0) {
				this.skip--;
				continue;
			}
			this.#bytes.push(text.charCodeAt(i) & 0xff);
			if (this.#bytes.length >= 65536) this.flush();
		}
	}
	text(text: string): void {
		this.flush();
		this.#parts.push(text);
	}
	flush(): void {
		if (!this.#bytes.length) return;
		const label = codePageLabel(this.#page) ?? 'windows-1252';
		let decoder: TextDecoder;
		try {
			decoder = new TextDecoder(label);
		} catch {
			decoder = new TextDecoder('windows-1252');
		}
		this.#parts.push(decoder.decode(Uint8Array.from(this.#bytes)));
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
	const writer = new Writer(fonts);
	walk(root, { suppress: false, page, uc: 1 }, writer, mode, page);
	const output = writer.result();
	if (mode === 'html') return { html: output };
	return { text: output.replace(/\r\n?/g, '\n').replace(/\n+$/, '') };
}

function walk(
	group: RtfGroup,
	inherited: State,
	writer: Writer,
	mode: 'html' | 'text' | 'rtf',
	defaultPage: number,
): void {
	const state = { ...inherited };
	const { word, starred } = destinationOf(group);
	if (word === 'fonttbl') return readFonts(group, defaultPage, writer.fonts);
	const htmlTag = mode === 'html' && word === 'htmltag';
	if (htmlTag) state.suppress = false;
	else if (word && (SKIPPED.has(word) || starred)) return;
	for (const item of group.items) {
		if (item.kind === 'group') {
			walk(item, state, writer, mode, defaultPage);
			continue;
		}
		if (item.kind === 'text') {
			if (!state.suppress) writer.bytes(item.data, state.page);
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
				break;
			case 'uc':
				state.uc = Math.max(0, Math.min(value ?? 1, 16));
				break;
			case 'u':
				if (state.suppress || value === undefined) break;
				writer.text(String.fromCharCode(value < 0 ? value + 65536 : value));
				writer.skip = state.uc;
				break;
			case 'par':
			case 'line':
			case 'sect':
			case 'page':
				if (!state.suppress) writer.text(mode === 'html' ? '\r\n' : '\n');
				break;
			case 'tab':
				if (!state.suppress) writer.text('\t');
				break;
			case 'cell':
				if (!state.suppress && mode === 'rtf') writer.text('\t');
				break;
			case 'row':
				if (!state.suppress && mode === 'rtf') writer.text('\n');
				break;
			default: {
				const symbol = Object.hasOwn(SYMBOLS, item.word) ? SYMBOLS[item.word] : undefined;
				if (symbol && !state.suppress) writer.text(symbol);
			}
		}
	}
	writer.flush();
}
