/**
 * collaboration-media-entry.ts: one entry of a room's `pptx:media` map, and the page-local URL
 * its bytes are shown from.
 */

import { rememberPictureDensity } from '../../../drawingml/picture-density';
import { decodeBase64, encodeBase64 } from '../../../digest/base64';
import { mayUseOriginBlobUrl } from '../../../opc/picture-url';
import { normalizeMimeType } from '../../../opc/safe-resource-url';
import { isInlineDataUrl } from './collaboration-media-token';

/** Half of the largest update a client accepts, leaving the other half for the slides. */
export const MAX_SHARED_MEDIA_BYTES = 16 * 1024 * 1024;

/** The longest reference a room entry may hold. */
export const MAX_MEDIA_REFERENCE_LENGTH = 2048;

/** A media entry: its bytes (`b`), a reference to the host's copy (`r`), or only its size. */
export interface MediaEntry {
	readonly t: string;
	readonly b?: Uint8Array;
	readonly n?: number;
	readonly r?: string;
}

/** Whether `value` is a reference a room entry may hold. */
export const isMediaReference = (value: unknown): value is string =>
	typeof value === 'string' && value.length > 0 && value.length <= MAX_MEDIA_REFERENCE_LENGTH;

/** Check an entry any peer may have written. */
export function readEntry(value: unknown): MediaEntry | 'invalid' | undefined {
	if (value === undefined) {
		return undefined;
	}
	if (typeof value !== 'object' || value === null) {
		return 'invalid';
	}
	const { t, b, n, r } = value as Record<string, unknown>;
	const type = normalizeMimeType(t);
	if (type === undefined) {
		return 'invalid';
	}
	if (b instanceof Uint8Array && b.length > 0 && b.length <= MAX_SHARED_MEDIA_BYTES) {
		return { t: type, b };
	}
	if (typeof r === 'string') {
		return b === undefined && isMediaReference(r) ? { t: type, r } : 'invalid';
	}
	return b === undefined && typeof n === 'number' ? { t: type, n } : 'invalid';
}

/** What an entry costs against the room's media budget. */
export function entrySize(value: unknown): number {
	const entry = readEntry(value);
	return typeof entry === 'object' ? (entry.b?.length ?? 0) : 0;
}

const isPlayable = (type: string): boolean => /^(?:audio|video)\//u.test(type);

/**
 * A URL of this page for `bytes`: a `blob:` URL for a raster picture, audio or video (types a
 * browser shows inertly when the URL is opened on its own), a `data:` URL for anything else,
 * whose origin is opaque.
 */
export function localUrlFor(bytes: Uint8Array, type: string, preferDataUrl = false): string {
	const url = globalThis.URL as { createObjectURL?: (blob: Blob) => string } | undefined;
	if (
		!preferDataUrl &&
		typeof url?.createObjectURL === 'function' &&
		typeof globalThis.Blob === 'function' &&
		(mayUseOriginBlobUrl(type) || isPlayable(type))
	) {
		const local = url.createObjectURL(new Blob([bytes.slice()], { type }));
		rememberPictureDensity(local, bytes);
		return local;
	}
	return `data:${type};base64,${encodeBase64(bytes)}`;
}

const OBJECT_ID = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/iu;

/** Only a complete object URL can name local media. Never pass a deck's address to fetch. */
async function readObjectUrl(url: string) {
	const id = url.slice(-36);
	if (!OBJECT_ID.test(id)) throw new Error('Invalid media object id');

	// Node and Bun keep the blobs in this thread. Check the whole spelling first because
	// resolveObjectURL can ignore a query or fragment appended to an otherwise valid URL.
	if (url === `blob:nodedata:${id}` || url === `blob:${id}`) {
		const blob = globalThis.process?.getBuiltinModule?.('node:buffer')?.resolveObjectURL?.(url);
		if (!blob) throw new Error('Unknown media object URL');
		return blob;
	}

	// Browsers have no direct blob lookup. Use the page's own origin, including a port or
	// an opaque "null" origin, and only the identifier from the document.
	const origin = globalThis.origin;
	if (!origin || url !== `blob:${origin}/${id}`) throw new Error('Expected a local media blob URL');
	const response = await fetch(`blob:${origin}/${id}`, { redirect: 'error', credentials: 'omit' });
	if (!response.ok) throw new Error('Unreadable media object URL');
	return response.blob();
}

/** The bytes behind a `blob:` or base64 `data:` URL of this page. */
export async function readLocalUrl(url: string): Promise<{ bytes: Uint8Array; type: string }> {
	if (isInlineDataUrl(url)) {
		// Decoded here: a page may not be allowed to request even its own `data:` URLs.
		const bytes = decodeBase64(url.slice(url.indexOf(',') + 1));
		if (!bytes) throw new Error('Expected base64 media');
		return {
			bytes,
			type: normalizeMimeType(url.slice(5, url.indexOf(';'))) ?? 'application/octet-stream',
		};
	}
	const blob = await readObjectUrl(url);
	return {
		bytes: new Uint8Array(await blob.arrayBuffer()),
		type: normalizeMimeType(blob.type.split(';', 1)[0]) ?? 'application/octet-stream',
	};
}
