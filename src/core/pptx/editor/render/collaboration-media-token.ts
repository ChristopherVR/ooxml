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

import { textMediaSource } from '../../core/utils/text-media-provenance';

const TOKEN_PREFIX = 'ooxml-media:';
const TOKEN = /^ooxml-media:([0-9a-f]{32})$/u;

const idByUrl = new Map<string, string>();
const urlById = new Map<string, string>();
let collecting: Set<string> | undefined;

/** What a place of the shared document holds now, for the file that is written there next. */
export interface HeldFile {
	/** The value there: a token, by which a file keeps its id, or the text of a file. */
	readonly current: unknown;
	/** Whether the text of the file is there. In a value with many files it is, once for each copy. */
	takes(url: string): boolean;
	/** The place is one of many in a value, where only a display URL tells equal files apart. */
	readonly isNested: boolean;
	/** The value is written at a new place, and the one it is at now goes. */
	readonly isMoved: boolean;
	/** Characters of the file that goes when another takes its place. */
	readonly replaced: number;
}

/** How one write to a document shares files that are text: `data:` URLs, and carried parts. */
export interface DataUrlIds {
	/**
	 * The media id the file is shared under, or `undefined` to write its text. A text run does not
	 * know the place it is written to, and gives no `held`.
	 */
	(url: string, held?: HeldFile): string | undefined;
	/** The room, when text runs remember the source of their files in it. */
	readonly room?: object | undefined;
}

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

/** A file as text: a `data:` URL, or the parts a pasted element brought along. */
const isFileText = (value: string, field?: string): boolean =>
	value.startsWith('data:') || field === 'carriedParts';

/** Whether a JSON text may hold files as text. */
export const holdsFiles = (json: string): boolean =>
	json.includes('"data:') || json.includes('"carriedParts":');

function sharedFile<T>(
	value: T,
	field: string | undefined,
	heldThere?: () => HeldFile,
): T | string {
	if (typeof value !== 'string' || isLiteralText(field)) {
		return value;
	}
	const text: string = value;
	if (isLocalOnlyUrl(text)) return shareMediaUrl(text);
	if (!isFileText(text, field)) return value;
	const id = dataUrlIds?.(text, heldThere?.());
	if (id === undefined) {
		// A display URL never supplies authored bytes, even after its room is closed or
		// if a caller submits a copied model to a different room.
		if (isMediaDisplayUrl(text)) {
			throw new Error('Collaboration media belongs to a different or closed room');
		}
		return value;
	}
	collecting?.add(id);
	return mediaToken(id);
}

/**
 * A page-local media URL becomes its token in the shared document, and a file its token when the
 * document does not take its text. `current` is what the document has there, nothing for a new
 * place; with `isMoved` the value is written at another place than that.
 */
export function sharedValue<T>(
	value: T,
	field?: string,
	current?: unknown,
	isMoved = false,
): T | string {
	return sharedFile(value, field, () => ({
		current,
		takes: (url) => url === current,
		isNested: false,
		isMoved,
		replaced:
			!isMoved && typeof current === 'string' && isFileText(current, field) ? current.length : 0,
	}));
}

/** How often each file is in `value` as text. */
function countFiles(value: unknown): Map<string, number> {
	const counts = new Map<string, number>();
	const pending: unknown[] = [value];
	while (pending.length > 0) {
		const next = pending.pop();
		if (typeof next !== 'object' || next === null) continue;
		for (const [key, child] of Object.entries(next)) {
			if (typeof child !== 'string') pending.push(child);
			else if (isFileText(child, key)) counts.set(child, (counts.get(child) ?? 0) + 1);
		}
	}
	return counts;
}

/**
 * Writes the files in a value with regard to `current`, the JSON text the document has there. The
 * value at the same path is only a fallback for data URLs that carry no room-local identity.
 */
function shareNested(
	current: unknown,
	isMoved: boolean,
): (this: object, key: string, value: unknown) => unknown {
	let previous: unknown;
	if (typeof current === 'string' && (current.includes('"ooxml-media:') || holdsFiles(current))) {
		try {
			previous = JSON.parse(current);
		} catch {
			// What cannot be read holds no file that could stay.
		}
	}
	let counts: Map<string, number> | undefined;
	const takes = (url: string): boolean => {
		const left = (counts ??= countFiles(previous)).get(url) ?? 0;
		if (left > 0) counts.set(url, left - 1);
		return left > 0;
	};
	const parents = new WeakMap<object, Record<string, unknown>>();
	let root = true;
	return function (key, value) {
		const before = root ? previous : parents.get(this)?.[key];
		root = false;
		if (typeof value === 'object' && value !== null) {
			if (typeof before === 'object' && before !== null) {
				parents.set(value, before as Record<string, unknown>);
			} else {
				parents.delete(value);
			}
		}
		return sharedFile(value, key, () => ({
			current: before,
			takes,
			isNested: true,
			isMoved,
			replaced: 0,
		}));
	};
}

/**
 * `JSON.stringify(value)`, with every page-local URL inside written as its token. For `current`,
 * a JSON text here, and `isMoved` see {@link sharedValue}.
 */
export function stringifyShared(value: unknown, current?: unknown, isMoved = false): string {
	const json = JSON.stringify(value);
	if (json === undefined) return json;
	const hasFiles = holdsFiles(json);
	if (!json.includes('"blob:')) {
		// What the document has already stays as it is, with the files in it.
		const staysAsItIs = !dataUrlIds || (json === current && !isMoved);
		if (!hasFiles || (staysAsItIs && !mayContainMediaDisplayUrl(json))) return json;
	}
	return JSON.stringify(value, shareNested(current, isMoved));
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
	const room = ids?.room;
	return JSON.stringify(value, function (this: object, key, item: unknown) {
		if (room && typeof item === 'string' && item.startsWith('data:')) {
			const source = textMediaSource(this, key, item, room);
			if (source !== undefined) {
				const id = mediaTokenId(source);
				if (id !== undefined) collecting?.add(id);
				return source;
			}
		}
		return sharedFile(item, key);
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
