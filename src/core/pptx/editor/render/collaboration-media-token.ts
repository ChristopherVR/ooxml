/**
 * collaboration-media-token.ts: how a page-local URL travels through a collaboration room.
 *
 * A `blob:` URL resolves only inside the page that made it. The loader gives every picture,
 * poster frame and picture fill such a URL, so writing it into the shared document would hand
 * every other participant a source that never loads. Instead each one is written as a media
 * token, `ooxml-media:<id>`, and its bytes are put in the room once under that id (see
 * collaboration-media.ts); every peer turns the bytes into a URL of its own.
 *
 * Object URLs belong to the page, not to one document, so the mapping between a URL and its
 * token is kept per page here. A URL this page minted from a room's bytes maps back to the
 * token it came from, so writing it again never uploads the bytes a second time. Equal files
 * have equal `data:` URLs, so those belong to one document: its bridge maps them (DataUrlIds).
 */

import { textMediaRoom, textMediaSource } from '../../core/utils/text-media-provenance';

const TOKEN_PREFIX = 'ooxml-media:';
const TOKEN = /^ooxml-media:([0-9a-f]{32})$/u;

const idByUrl = new Map<string, string>();
const urlById = new Map<string, string>();
let collecting: Set<string> | undefined;

/** The media id a document shares a `data:` URL under, or `undefined` to write its text. */
export type DataUrlIds = (
	url: string,
	previousId?: string,
	preserveSource?: boolean,
) => string | undefined;

// A valid MIME parameter: it changes neither the underlying MIME type nor the base64 body.
// A distinct URL survives DOM/editor reconstruction and structuredClone without model metadata.
const DISPLAY_PARAMETER = 'ooxml-live-text';
const DISPLAY_HEADER = new RegExp(
	`^data:[^;,]+(?:;[^;,]+)*;${DISPLAY_PARAMETER}=[0-9a-f]{32};base64,`,
	'iu',
);

export function isMediaDisplayUrl(url: string): boolean {
	return DISPLAY_HEADER.test(url);
}

export function mediaDisplayUrl(url: string): string {
	return url.replace(/;base64,/iu, `;${DISPLAY_PARAMETER}=${newMediaId()};base64,`);
}

const DISPLAY_MARKER = new RegExp(`;${DISPLAY_PARAMETER}=`, 'iu');

/** Fast-path hint for JSON that may contain room-local display URLs. */
export function mayContainMediaDisplayUrl(json: string): boolean {
	return DISPLAY_MARKER.test(json);
}

// How the document being written shares `data:` URLs.
let dataUrlIds: DataUrlIds | undefined;

/** Whether `value` is a page-local URL that must not enter the shared document as is. */
export function isLocalOnlyUrl(value: unknown): value is string {
	return typeof value === 'string' && value.startsWith('blob:');
}

/** Whether `value` is a base64 `data:` URL, whose bytes can be read without a request. */
export function isInlineDataUrl(value: unknown): value is string {
	return typeof value === 'string' && /^data:[^,;]+(?:;[^,;]+)*; *base64,/iu.test(value);
}

/** The id inside a well-formed media token, or `undefined`. */
export function mediaTokenId(value: unknown): string | undefined {
	return typeof value === 'string' && value.startsWith(TOKEN_PREFIX)
		? TOKEN.exec(value)?.[1]
		: undefined;
}

export function mediaToken(id: string): string {
	return `${TOKEN_PREFIX}${id}`;
}

/** A new media id: unguessable, so one room cannot name another room's media. */
export function newMediaId(): string {
	const bytes = new Uint8Array(16);
	globalThis.crypto.getRandomValues(bytes);
	return Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('');
}

/** Record that `url` (a URL this page made) stands for media `id`; the first URL of an id stays. */
export function rememberMediaUrl(url: string, id: string): void {
	idByUrl.set(url, id);
	if (!urlById.has(id)) {
		urlById.set(id, url);
	}
}

/** Forget `url`, for example once it has been revoked. */
export function forgetMediaUrl(url: string): void {
	const id = idByUrl.get(url);
	idByUrl.delete(url);
	if (id !== undefined && urlById.get(id) === url) {
		urlById.delete(id);
	}
}

/** The media id a URL of this page stands for, if it was shared or minted. */
export function mediaIdOf(url: string): string | undefined {
	return idByUrl.get(url);
}

/** The URL this page holds for media `id`, if it made or minted one. */
export function mediaUrlOf(id: string): string | undefined {
	return urlById.get(id);
}

/**
 * The token a page-local URL is written as. The same URL always gets the same token, and a
 * URL minted from a token gets that token back.
 */
export function shareMediaUrl(url: string): string {
	let id = idByUrl.get(url);
	if (id === undefined) {
		id = newMediaId();
		rememberMediaUrl(url, id);
	}
	collecting?.add(id);
	return mediaToken(id);
}

/** Text runs also appear in the preserved DrawingML. Neither copy is a media reference. */
export function isLiteralText(field?: string): boolean {
	return field === 'notes' || field === 'text' || field === 'a:t' || field === '#text';
}

/** A page-local media URL becomes its token in the shared document. */
export function sharedValue<T>(
	value: T,
	field?: string,
	current?: unknown,
	preserveSource?: boolean,
): T | string {
	if (typeof value !== 'string' || isLiteralText(field)) {
		return value;
	}
	const text: string = value;
	if (text.startsWith('blob:')) return shareMediaUrl(text);
	if (!text.startsWith('data:')) return value;
	// A display URL never supplies authored bytes, even after its room is closed or
	// if a caller submits a copied model to a different room.
	const isDisplay = isMediaDisplayUrl(text);
	const id =
		isDisplay || value !== current
			? dataUrlIds?.(text, mediaTokenId(current), preserveSource)
			: undefined;
	if (isDisplay && id === undefined) {
		throw new Error('Collaboration media belongs to a different or closed room');
	}
	if (id === undefined) {
		return value;
	}
	collecting?.add(id);
	return mediaToken(id);
}

const sharedReplacer = (key: string, value: unknown): unknown =>
	sharedValue(value, key, undefined, true);

/** Use the previous slot only as a fallback for data URLs that carry no room-local identity. */
function preserveMediaData(current: string): (key: string, value: unknown) => unknown {
	let previous: unknown;
	try {
		previous = JSON.parse(current);
	} catch {
		return sharedReplacer;
	}
	const parents = new WeakMap<object, Record<string, unknown>>();
	let root = true;
	return function (this: object, key, value) {
		const before = root ? previous : parents.get(this)?.[key];
		root = false;
		if (typeof value === 'object' && value !== null) {
			if (typeof before === 'object' && before !== null) {
				parents.set(value, before as Record<string, unknown>);
			} else {
				parents.delete(value);
			}
		}
		return sharedValue(value, key, before, true);
	};
}

/** `JSON.stringify(value)`, with every page-local URL inside written as its token. */
export function stringifyShared(value: unknown, current?: unknown): string {
	const json = JSON.stringify(value);
	if (json === undefined) return json;
	const hasData =
		json.includes('"data:') && (dataUrlIds !== undefined || mayContainMediaDisplayUrl(json));
	if (!hasData && !json.includes('"blob:')) return json;
	const replacer =
		hasData && typeof current === 'string' && /"(?:data:|ooxml-media:)/u.test(current)
			? preserveMediaData(current)
			: sharedReplacer;
	return JSON.stringify(value, replacer);
}

/** Encode a rich-text attribute, using only the source carried by its actual URL field. */
export function stringifySharedText(value: unknown): string {
	const ids = dataUrlIds;
	const json = JSON.stringify(value);
	if (
		json === undefined ||
		(!json.includes('"blob:') &&
			!(json.includes('"data:') && (ids || mayContainMediaDisplayUrl(json))))
	) {
		return json;
	}
	const room = ids && textMediaRoom(ids);
	return JSON.stringify(value, function (this: object, key, item: unknown) {
		if (room && typeof item === 'string' && item.startsWith('data:')) {
			const source = textMediaSource(this, key, item, room);
			if (source !== undefined) {
				const id = mediaTokenId(source);
				if (id !== undefined) collecting?.add(id);
				return source;
			}
		}
		return sharedValue(item, key, undefined, true);
	});
}

/**
 * Run `write` and return the ids of the media tokens it wrote, so the caller can put their
 * bytes in the room. Writes are synchronous, so the collector sees exactly this call's tokens.
 * A `data:` URL is written as a token too when `ids` gives a media id for it.
 */
export function collectSharedMedia(write: () => void, ids?: DataUrlIds): Set<string> {
	const outer = collecting;
	const outerIds = dataUrlIds;
	const written = new Set<string>();
	collecting = written;
	dataUrlIds = ids;
	try {
		write();
	} finally {
		collecting = outer;
		dataUrlIds = outerIds;
		if (outer) {
			for (const id of written) {
				outer.add(id);
			}
		}
	}
	return written;
}
