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
import {
	createDocument,
	type DocumentModel,
	type InlineImage,
	type PendingMediaPart,
} from '../model';

/** The most blocks (paragraphs and tables, those in cells included) the chunks of a file may hold. */
export const MAX_CHUNK_BLOCKS = 20_000;

export interface ReadChunk {
	model: DocumentModel;
	media: ReadonlyMap<string, PendingMediaPart | Uint8Array>;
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
	attachments: readonly EmailAttachment[] = [],
): ReadChunk {
	const model = createDocument();
	model.blocks = [];
	const { context, pictures, catalog } = htmlMergeContext(model);
	const byId = new Map(attachments.map((item) => [item.contentId, item]));
	const picture = (attrs: ReadonlyMap<string, string>): InlineImage | undefined => {
		try {
			const id = /^cid:(.{1,512})$/i.exec(attrs.get('src') ?? '')?.[1];
			const attached = id === undefined ? undefined : byId.get(id);
			if (!attached) return pictures.html(attrs);
			return pictures.picture({
				bytes: attached.bytes,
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
	return { model, media: pictures.media };
}

/** A web archive (MHTML, RFC 2557): its HTML with the pictures it names by `cid:`. */
export function readArchiveChunk(bytes: Uint8Array): ReadChunk {
	const { body, attachments } = parseEml(bytes, {
		limits: { maxDepth: 4, maxParts: 500, maxDecodedBytes: 2 * bytes.length + 1024 },
	});
	return body.html === undefined
		? readTextChunk(body.text ?? '')
		: readHtmlChunk(body.html, attachments);
}

export function readTextChunk(text: string): ReadChunk {
	const lines = text.split(/\r\n|[\r\n\f]/, MAX_CHUNK_BLOCKS + 1);
	// The line end that closes the last line does not start another one.
	if (lines.length > 1 && lines.length <= MAX_CHUNK_BLOCKS && !lines.at(-1)) lines.pop();
	const model = createDocument();
	model.blocks = lines.map((line, index) => ({
		type: 'paragraph',
		id: `p${index}`,
		runs: [{ text: line }],
	}));
	return { model, media: new Map() };
}
