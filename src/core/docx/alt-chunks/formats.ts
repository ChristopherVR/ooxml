// The HTML, web archive and plain text forms of a `w:altChunk`, read into a document model of
// their own. Every reader is DOM-free and bounded, and none of them fetches anything: a picture is
// shown only when its bytes are in the chunk itself.
import { decodeText } from '../../email/charsets';
import { parseEml } from '../../email/eml';
import type { EmailAttachment } from '../../email/model';
import { readEmailStyleSheet, sheetDeclarations } from '../../email/html-style';
import {
	cssPoints,
	firstFontFamily,
	parseDeclarations,
	serializeDeclarations,
} from '../clipboard/css';
import { htmlMergeContext } from '../mail-merge/html-values';
import { readHtmlMergeValue, type HtmlMergeContext } from '../mail-merge/html-content';
import { dimension } from '../mail-merge/merge-pictures';
import {
	createDocument,
	type DocumentModel,
	type InlineImage,
	type PendingMediaPart,
} from '../model';

export type Reason = 'limit' | 'external' | 'format' | 'damaged' | 'place';

/** Says why a chunk is not shown; the rest of the document is. */
export class ChunkRefused extends Error {
	constructor(readonly reason: Reason) {
		super(reason);
	}
}

/** The function a reader calls for each block it makes: past `most` the chunk is refused. */
export function blockLimit(most: number): () => void {
	let left = most;
	return () => {
		if (--left < 0) throw new ChunkRefused('limit');
	};
}

/** The most HTML tokens of a chunk read with their formatting; the rest is plain text. */
const MAX_CHUNK_TOKENS = 200_000;

/** The most blocks (paragraphs and tables, those in cells included) the chunks of a file may hold. */
export const MAX_CHUNK_BLOCKS = 20_000;

export interface ReadChunk {
	model: DocumentModel;
	media: ReadonlyMap<string, PendingMediaPart | Uint8Array>;
	/** Some of its pictures or objects are not shown. */
	incomplete?: boolean;
	/** Its end lost its formatting. */
	truncated?: boolean;
}

/** Text that starts with a UTF-16 byte order mark; the UTF-8 one is left to the decoder. */
function utf16(bytes: Uint8Array): string | undefined {
	if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
	if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
	return undefined;
}

/** The text of a plain text part: its byte order mark, else UTF-8, else Windows-1252. */
export const decodePlain = (bytes: Uint8Array): string =>
	utf16(bytes) ?? decodeText(bytes, undefined);

/** The text of an HTML part: its byte order mark, else the encoding it declares, else UTF-8. */
export function decodeHtml(bytes: Uint8Array): string {
	const head = decodeText(bytes.subarray(0, 1024), 'windows-1252');
	const declared = /\b(?:charset|encoding)=["']?([\w-]{1,40})/i.exec(head)?.[1];
	// A declaration readable as ASCII cannot be true when it names UTF-16.
	return (
		utf16(bytes) ??
		decodeText(bytes, declared && !/^utf-?16/i.test(declared) ? declared : undefined)
	);
}

/**
 * The style of each element from the `<style>` blocks of `html` itself: simple selectors (`p`,
 * `.note`, `p.note`, `#id`) in cascade order, then its own `style`. A linked or imported sheet is
 * never fetched. The matching is bounded by the sheet reader.
 */
function htmlStyles(html: string): NonNullable<HtmlMergeContext['styled']> {
	const sheet = readEmailStyleSheet(html);
	// Only what is used stays, so a rule with many properties costs nothing for each element.
	for (const rules of [sheet.universal, ...sheet.byKey.values()])
		for (const rule of rules)
			rule.declarations = rule.declarations.filter(([property]) => STYLE_PROPERTIES.has(property));
	return (name, attrs) => {
		const css = new Map(sheetDeclarations(sheet, { name, attrs, children: [] }));
		for (const [property, value] of parseDeclarations(attrs.get('style')))
			if (STYLE_PROPERTIES.has(property))
				css.set(property, value.replace(/!important/gi, '').trim());
		if (!css.size) return { attrs, format: {} };
		const points = cssPoints(css.get('font-size'));
		const family = firstFontFamily(css.get('font-family'));
		const named = family && !GENERIC_FAMILIES.test(family) && family.length <= 64;
		return {
			attrs: new Map(attrs).set('style', serializeDeclarations(css)),
			format: {
				// Word's sizes: half points from 1 to 1638.
				...(points !== undefined &&
					points >= 1 &&
					points <= 1638 && { fontSize: Math.round(points * 2) / 2 }),
				...(named && { fontFamily: family }),
			},
		};
	};
}

const STYLE_PROPERTIES = new Set([
	'color',
	'font-family',
	'font-size',
	'font-style',
	'font-weight',
	'text-align',
	'text-decoration',
	'text-decoration-line',
]);

/** Names that stand for whatever font the reader has, which a document cannot name. */
const GENERIC_FAMILIES =
	/^(?:serif|sans-serif|monospace|cursive|fantasy|system-ui|inherit|initial|unset|ui-[a-z-]+|-.*)$/i;

export function readHtmlChunk(
	html: string,
	maxBlocks: number,
	attachments: readonly EmailAttachment[] = [],
	base?: string,
): ReadChunk {
	const model = createDocument();
	model.blocks = [];
	const { context, pictures, catalog } = htmlMergeContext(model);
	const block = blockLimit(maxBlocks);
	const byId = new Map(attachments.map((item) => [item.contentId, item]));
	const byLocation = locatedParts(attachments, base);
	const picture = (attrs: ReadonlyMap<string, string>): InlineImage | undefined => {
		try {
			const src = attrs.get('src') ?? '';
			const id = /^cid:(.{1,512})$/i.exec(src)?.[1];
			const attached = id === undefined ? byLocation(src) : byId.get(id);
			if (!attached) return pictures.html(attrs);
			const widthPx = dimension(attrs.get('width'));
			const heightPx = dimension(attrs.get('height'));
			return pictures.picture({
				bytes: attached.bytes,
				...(widthPx !== undefined && { widthPx }),
				...(heightPx !== undefined && { heightPx }),
				...(attrs.has('alt') && { altText: attrs.get('alt')! }),
			});
		} catch {
			// Not a picture this reader shows, or past the limits on pictures.
			return undefined;
		}
	};
	const host = { type: 'paragraph' as const, id: '', runs: [] };
	const content = readHtmlMergeValue(html, { text: '' }, host, {
		...context,
		id: () => {
			block();
			return context.id();
		},
		maxTokens: MAX_CHUNK_TOKENS,
		picture,
		styled: htmlStyles(html),
	});
	model.blocks = content.inline
		? content.runs.length
			? [{ type: 'paragraph', id: context.id(), runs: content.runs }]
			: []
		: content.blocks;
	const lists = catalog();
	if (lists) model.numberingCatalog = lists;
	return {
		model,
		media: pictures.media,
		incomplete: content.issues.includes('image-refused'),
		truncated: content.truncated ?? false,
	};
}

/** The longest address of a picture that is looked up. */
const MAX_ADDRESS = 2048;

/**
 * Finds the part of a web archive that an address in its HTML names by `Content-Location`. Both are
 * made absolute first (RFC 2557, section 5): against the HTML's own location, else a made-up one.
 * The addresses are only compared, never opened.
 */
function locatedParts(
	attachments: readonly EmailAttachment[],
	base: string | undefined,
): (address: string) => EmailAttachment | undefined {
	const absolute = (address: string, from: string): string | undefined => {
		if (!address || address.length > MAX_ADDRESS) return undefined;
		try {
			const url = new URL(address, from);
			url.hash = '';
			return url.href;
		} catch {
			return undefined;
		}
	};
	const nowhere = 'thismessage:/';
	const root = (base && absolute(base, nowhere)) || nowhere;
	const parts = new Map<string, EmailAttachment>();
	for (const item of attachments) {
		const location = absolute(item.contentLocation ?? '', root);
		if (location !== undefined && !parts.has(location)) parts.set(location, item);
	}
	return (address) => (parts.size ? parts.get(absolute(address, root) ?? '') : undefined);
}

/**
 * A web archive (MHTML, RFC 2557): its HTML with the pictures it names by `cid:` or by the location
 * they were saved from.
 */
export function readArchiveChunk(bytes: Uint8Array, maxBlocks: number): ReadChunk {
	const { body, attachments } = parseEml(bytes, {
		limits: { maxDepth: 4, maxParts: 500, maxDecodedBytes: 2 * bytes.length + 1024 },
	});
	return body.html === undefined
		? readTextChunk(body.text ?? '', maxBlocks)
		: readHtmlChunk(body.html, maxBlocks, attachments, body.htmlLocation);
}

export function readTextChunk(text: string, maxBlocks: number): ReadChunk {
	const lines = text.split(/\r\n|[\r\n\f]/, maxBlocks + 2);
	// The line end that closes the last line does not start another one.
	if (lines.length > 1 && !lines.at(-1)) lines.pop();
	if (lines.length > maxBlocks) throw new ChunkRefused('limit');
	const model = createDocument();
	model.blocks = lines.map((line, index) => ({
		type: 'paragraph',
		id: `p${index}`,
		runs: [{ text: line }],
	}));
	return { model, media: new Map() };
}
