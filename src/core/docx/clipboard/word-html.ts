/**
 * Normalises the HTML Word puts on the clipboard into plain HTML the editor's parser reads:
 * `mso-list` paragraphs become list paragraphs (`data-num-id`, `data-ilvl`) with their marker
 * text removed, `class=MsoXxx` and heading tags become paragraph style references, Word-only run
 * properties become `data-run-props`, fields keep their codes (`data-field`), and conditional
 * comments, namespaced tags and `mso-` CSS are dropped. DOM-free: string in, string out.
 */
import { parseDeclarations, serializeDeclarations } from './css';
import {
	decodeEntities,
	escapeText,
	startTag,
	tokenizeHtml,
	tokensText,
	type HtmlToken,
} from './html-tokens';
import { clipboardFragment, isWordClipboardHtml } from './word-fragment';
import { elementEnd, listReference, scanWordLists, type WordClipboardList } from './word-list-scan';
import { wordRunStyle, type PastedRunProperties } from './word-runs';
import { characterStyleName, paragraphStyleName, readWordStyleSheet } from './word-styles';
import { FieldTracker } from './word-fields';
import { ClipboardTableReader } from './table-reader';
import { ROW_DATA, TABLE_DATA, CELL_DATA } from './table-data';
import {
	noteBodies,
	noteBodyId,
	noteReference,
	type ClipboardNoteKind,
	type ClipboardNoteReference,
} from './word-notes';
import type { InlineImage } from '../model';

/**
 * Word's Paste Options: `source` keeps the copied styles and direct formatting; `merge` keeps
 * lists and emphasis (bold, italic, underline, strikethrough, super- and subscript) and lets the
 * text take the formatting of the place it is pasted.
 */
export type WordPasteMode = 'source' | 'merge';

export interface WordClipboardOptions {
	mode?: WordPasteMode;
	/** Resolve visible images in fragment order. Never open a Word clip file or web URL. */
	picture?(source: string, index: number): InlineImage | undefined;
	/** Allocate a fresh reference only if the destination can keep the note's paragraphs. */
	note?(kind: ClipboardNoteKind, html: string): ClipboardNoteReference | undefined;
	/** The `numId` to give one pasted list (called once per list), or `undefined` for none. */
	numId?(list: WordClipboardList): number | undefined;
	/** The id of the destination's paragraph style named `name`, or `undefined` when it has none. */
	paragraphStyleId?(name: string, css?: ReadonlyMap<string, string>): string | undefined;
	/** The id of the destination's table style named `name`, or `undefined` when it has none. */
	tableStyleId?(name: string): string | undefined;
	/** The id of the destination's character style named `name`. */
	characterStyleId?(name: string, css?: ReadonlyMap<string, string>): string | undefined;
}

const PARAGRAPHS = /^(p|h[1-6])$/;
const EMPHASIS = new Set(['b', 'strong', 'i', 'em', 'u', 's', 'strike', 'sup', 'sub']);
const RUNS = new Set([...EMPHASIS, 'span', 'font']);
const STRUCTURE = new Set(['table', 'thead', 'tbody', 'tfoot', 'tr', 'td', 'th', 'ul', 'ol', 'li']);
const DROPPED = new Set(['style', 'script', 'title', 'xml', 'head', 'object', 'iframe']);
/** Downlevel-revealed content that only stands in for what the editor reads elsewhere. */
const KEPT_CONDITIONS = new Set(['!vml']);

interface Open {
	/** The source tag the entry closes on. */
	source: string;
	/** The end tags written for it (empty when the element was unwrapped). */
	closing: string;
	props: PastedRunProperties;
}

/** Where an element is; kept with it, so that no token goes through everything open around it. */
interface Place {
	/** The table cell, which its entry identifies, or `body` outside tables. */
	cell: Open | 'body';
	/** Whether a paragraph is open. */
	paragraph: boolean;
}

/** Whether the tokens hold text alone, as a copy from inside a sentence may: no block to be in. */
const inlineOnly = (tokens: readonly HtmlToken[]) =>
	!tokens.some(
		(token) => token.kind === 'open' && (PARAGRAPHS.test(token.name) || STRUCTURE.has(token.name)),
	);

/** Tags nested deeper than this give their text alone: Word closes what it opens. */
const MAX_OPEN = 2000;

/** The paragraph attributes the editor reads, for one Word paragraph. */
function paragraphAttributes(
	token: Extract<HtmlToken, { kind: 'open' }>,
	sheet: ReturnType<typeof readWordStyleSheet>,
	options: WordClipboardOptions,
	numIds: Map<string, number | undefined>,
): Record<string, string | undefined> {
	const declarations = parseDeclarations(token.attrs.get('style'));
	const align = declarations.get('text-align') ?? token.attrs.get('align');
	const reference = listReference(token.attrs.get('style'));
	const numId = reference ? numIds.get(reference.key) : undefined;
	const styleName =
		options.mode === 'merge'
			? undefined
			: paragraphStyleName(sheet, token.attrs.get('class'), token.name);
	const style = styleName
		? options.paragraphStyleId?.(
				styleName,
				sheet.classDeclarations.get(token.attrs.get('class') ?? '') ??
					sheet.headings.get(token.name),
			)
		: undefined;
	return {
		style:
			align && /^(left|right|center|justify)$/i.test(align)
				? `text-align:${align.toLowerCase()}`
				: undefined,
		dir: token.attrs.get('dir'),
		'data-docx-paragraph-style': style,
		'data-num-id': numId === undefined ? undefined : String(numId),
		'data-ilvl': numId === undefined || !reference ? undefined : String(reference.level),
	};
}

/**
 * The markup written for one run element. Formatting the editor reads from spans only (fonts,
 * colour, highlight, run properties) goes on a span, inside the emphasis tag when there is one.
 */
function runElement(
	token: Extract<HtmlToken, { kind: 'open' }>,
	inherited: PastedRunProperties,
	sheet: ReturnType<typeof readWordStyleSheet>,
	options: WordClipboardOptions,
): { opening: string; closing: string; props: PastedRunProperties } {
	const { tag, attrs, props } = runTag(token, inherited, sheet, options);
	const span = Object.values(attrs).some(Boolean);
	const tags = [...(tag ? [tag] : []), ...(span ? ['span'] : [])];
	return {
		opening: (tag ? `<${tag}>` : '') + (span ? startTag('span', attrs) : ''),
		closing: tags
			.reverse()
			.map((name) => `</${name}>`)
			.join(''),
		props,
	};
}

function runTag(
	token: Extract<HtmlToken, { kind: 'open' }>,
	inherited: PastedRunProperties,
	sheet: ReturnType<typeof readWordStyleSheet>,
	options: WordClipboardOptions,
): { tag: string | null; attrs: Record<string, string | undefined>; props: PastedRunProperties } {
	const name =
		token.name === 'strong'
			? 'b'
			: token.name === 'em'
				? 'i'
				: token.name === 'strike'
					? 's'
					: token.name;
	const run = wordRunStyle(parseDeclarations(token.attrs.get('style')));
	if (options.mode === 'merge') {
		const tag = EMPHASIS.has(name) && !(name === 's' && run.dropStrike) ? name : null;
		return { tag, attrs: {}, props: inherited };
	}
	const own = Object.keys(run.props).length > 0;
	const props = own ? { ...inherited, ...run.props } : inherited;
	const characterName = characterStyleName(sheet, token.attrs.get('class'));
	const characterStyle = characterName
		? options.characterStyleId?.(
				characterName,
				sheet.characterDeclarations.get(token.attrs.get('class') ?? ''),
			)
		: undefined;
	const css = serializeDeclarations(run.css);
	const attrs = {
		style: css || undefined,
		lang: token.attrs.get('lang'),
		'data-run-props': own ? JSON.stringify(props) : undefined,
		'data-docx-style': characterStyle,
	};
	const tag = EMPHASIS.has(name) && !(name === 's' && run.dropStrike) ? name : null;
	return { tag, attrs, props };
}

/** Whether a Word note anchor (`mso-footnote-id:ftn1`); a reference or a body's link back. */
function noteBacklink(declarations: ReadonlyMap<string, string>): boolean {
	return declarations.has('mso-footnote-id') || declarations.has('mso-endnote-id');
}

function linkAttributes(
	token: Extract<HtmlToken, { kind: 'open' }>,
): Record<string, string> | null {
	const href = token.attrs.get('href') ?? '';
	// Bookmarks and links into Word's own clip files (`#_ftn1`, `#_Toc...`) lead nowhere here.
	return /^(https?:|mailto:|ftp:|tel:)/i.test(href)
		? { href, title: token.attrs.get('title') ?? '' }
		: null;
}

/**
 * Word's clipboard HTML as the editor's HTML, or `null` when `html` did not come from Word (the
 * caller then pastes it unchanged).
 */
export function normalizeWordClipboardHtml(
	html: string,
	options: WordClipboardOptions = {},
): string | null {
	if (!isWordClipboardHtml(html)) return null;
	const sheet = readWordStyleSheet(html);
	const tokens = tokenizeHtml(clipboardFragment(html));
	const notes =
		options.note && /mso-element\s*:\s*(?:footnote|endnote)/i.test(html)
			? noteBodies(tokenizeHtml(html))
			: undefined;
	const tables = new ClipboardTableReader(html, tokens, (className) => {
		const style = sheet.classes.get(className);
		// `MsoNormalTable` is a table without a style.
		return !style || className === 'MsoNormalTable'
			? undefined
			: options.tableStyleId?.(style.name);
	});
	return normalizeTokens(tokens, sheet, options, notes, tables);
}

function normalizeTokens(
	tokens: HtmlToken[],
	sheet: ReturnType<typeof readWordStyleSheet>,
	options: WordClipboardOptions,
	notes?: Map<string, HtmlToken[]>,
	tables?: ClipboardTableReader,
): string {
	const inserted = new Set<string>();
	const numIds = new Map<string, number | undefined>();
	for (const [key, list] of scanWordLists(tokens, sheet)) numIds.set(key, options.numId?.(list));
	let out = '';
	const stack: (Open & { place: Place })[] = [];
	const hidden: boolean[] = [];
	const fields = new FieldTracker();
	const inline = inlineOnly(tokens);
	let picture = 0;
	const props = (): PastedRunProperties => stack.at(-1)?.props ?? {};
	// A fragment of text alone is one paragraph's content.
	const place = (): Place => stack.at(-1)?.place ?? { cell: 'body', paragraph: inline };
	const close = (entry: Open) => {
		out += entry.closing;
	};
	for (let index = 0; index < tokens.length; index++) {
		const token = tokens[index]!;
		if (token.kind === 'marker') {
			if (token.condition === null) hidden.pop();
			else
				hidden.push(
					hidden.includes(true) || !KEPT_CONDITIONS.has(token.condition.replace(/\s+/g, '')),
				);
			continue;
		}
		if (hidden.includes(true)) continue;
		if (token.kind === 'comment') {
			const { cell, paragraph } = place();
			fields.comment(token.text, out.length, paragraph ? cell : undefined);
			continue;
		}
		if (token.kind === 'text') {
			if (fields.inCode) fields.addCode(decodeEntities(token.text));
			else {
				const from = out.length;
				out += token.text;
				// Line breaks between paragraphs are no part of a field's result.
				if (/\S/.test(token.text)) fields.text(from, out.length);
			}
			continue;
		}
		if (token.kind === 'close') {
			tables?.close(token.name);
			let at = stack.length - 1;
			while (at >= 0 && stack[at]!.source !== token.name) at--;
			if (at < 0) continue;
			while (stack.length > at) close(stack.pop()!);
			continue;
		}
		const { name } = token;
		const declarations = parseDeclarations(token.attrs.get('style'));
		if (DROPPED.has(name) || declarations.get('mso-list')?.toLowerCase() === 'ignore') {
			index = elementEnd(tokens, index) - 1;
			continue;
		}
		if (name === 'div' && inserted.has(noteBodyId(token) ?? '')) {
			index = elementEnd(tokens, index) - 1;
			continue;
		}
		const reference = noteReference(token);
		if (!reference && name === 'a' && noteBacklink(declarations)) {
			// A note body kept as text (not inserted as a note) keeps its number before the text.
			const end = elementEnd(tokens, index);
			const number = /\d+/.exec(tokensText(tokens.slice(index + 1, end)))?.[0] ?? '*';
			out += `<sup>${escapeText(number)}</sup>`;
			index = end - 1;
			continue;
		}
		if (reference) {
			const end = elementEnd(tokens, index);
			const number = /\d+/.exec(tokensText(tokens.slice(index + 1, end)))?.[0] ?? '*';
			const body = notes?.get(reference.id);
			const note =
				body && !inserted.has(reference.id)
					? options.note?.(reference.kind, normalizeTokens(body, sheet, options))
					: undefined;
			if (note) inserted.add(reference.id);
			out +=
				startTag(
					'sup',
					note
						? {
								'data-docx-note-kind': reference.kind,
								'data-docx-note-id': note.id,
								'data-run-properties': note.format,
							}
						: {},
				) +
				escapeText(number) +
				'</sup>';
			index = end - 1;
			continue;
		}
		if (name === 'br' || name === 'img' || name === 'hr') {
			if (name === 'br') out += '<br>';
			if (name === 'img' && options.picture) {
				const image = options.picture(token.attrs.get('src') ?? '', picture++);
				const alt = token.attrs.get('alt') ?? '';
				if (!image) {
					out += escapeText(alt);
					continue;
				}
				const w = Number(token.attrs.get('width'));
				const h = Number(token.attrs.get('height'));
				const resize = w > 0 && h > 0 && w <= image.widthPx && h <= image.heightPx;
				out += startTag('img', {
					'data-docx-image': '1',
					'data-part-name': image.partName,
					'data-content-type': image.contentType,
					'data-width-px': String(resize ? w : image.widthPx),
					'data-height-px': String(resize ? h : image.heightPx),
					alt,
				});
			} else if (name === 'img')
				out += startTag('img', {
					src: token.attrs.get('src'),
					alt: token.attrs.get('alt'),
					width: token.attrs.get('width'),
					height: token.attrs.get('height'),
				});
			continue;
		}
		if (token.selfClosing || stack.length >= MAX_OPEN) continue;
		if (tables?.placeholder(token)) {
			index = elementEnd(tokens, index) - 1;
			continue;
		}
		const format = tables?.open(token, index)?.attrs;
		let entry: Open;
		if (name === 'o:p') {
			// `<o:p>&nbsp;</o:p>` is how Word keeps an empty paragraph from collapsing.
			const end = elementEnd(tokens, index);
			const inner = tokens.slice(index + 1, end - 1);
			if (inner.every((t) => t.kind === 'text' && /^(\s|&nbsp;)*$/.test(t.text))) {
				index = end - 1;
				continue;
			}
			entry = { source: name, closing: '', props: props() };
		} else if (PARAGRAPHS.test(name)) {
			out += startTag('p', paragraphAttributes(token, sheet, options, numIds));
			entry = { source: name, closing: '</p>', props: {} };
		} else if (RUNS.has(name)) {
			const run = runElement(token, props(), sheet, options);
			out += run.opening;
			entry = { source: name, closing: run.closing, props: run.props };
		} else if (name === 'a') {
			const link = linkAttributes(token);
			if (link) out += startTag('a', link);
			entry = { source: name, closing: link ? '</a>' : '', props: props() };
		} else if (STRUCTURE.has(name)) {
			out += startTag(name, {
				colspan: token.attrs.get('colspan'),
				rowspan: token.attrs.get('rowspan'),
				[TABLE_DATA]: format?.[TABLE_DATA],
				[ROW_DATA]: format?.[ROW_DATA],
				[CELL_DATA]: format?.[CELL_DATA],
			});
			entry = { source: name, closing: `</${name}>`, props: {} };
		} else {
			// Word's wrappers (`div`, `font`, `o:`/`w:`/`v:` tags) carry nothing the editor reads.
			entry = { source: name, closing: '', props: props() };
		}
		const { cell, paragraph } = place();
		stack.push({
			...entry,
			place: {
				cell: name === 'td' || name === 'th' ? entry : cell,
				paragraph: paragraph || PARAGRAPHS.test(name),
			},
		});
	}
	while (stack.length) close(stack.pop()!);
	return fields.finish(out).trim();
}
