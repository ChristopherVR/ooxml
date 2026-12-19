/**
 * collaboration-media.ts: the deck's pictures and media inside a collaboration room.
 *
 * The slides in the room name their pictures and media by media token (see
 * collaboration-media-token.ts); the bytes behind each token live once in the `pptx:media`
 * map, `{ t: <MIME type>, b: <bytes> }` under the token's id. The participant whose page
 * holds the URL puts the bytes there after writing the slides that use it; every other
 * participant turns them into a URL of its own when it reads those slides.
 *
 * Limits. The whole room reaches a joiner in its first sync, and every client refuses an
 * update over `MAX_UPDATE_BYTES` (`ooxml-core/collab`), so the media of one room are kept
 * under {@link MAX_SHARED_MEDIA_BYTES}. A file that would go over it is not sent: its entry
 * keeps only its type and size (`{ t, n }`), and the participants who read it are told it
 * was too large to share. Entries no slide refers to any more are removed before new bytes
 * are added.
 *
 * Linked content (a picture or video at an `http(s)` URL) is never fetched and re-sent: it
 * stays a link in the room, and each viewer decides where it draws the deck whether its
 * browser may request it (Enable Content, `allowExternalContent`).
 *
 * Host storage. A host that keeps files in its own storage can set `storeMedia` and
 * `loadMedia`. New bytes are then given to `storeMedia`, and the room keeps only the
 * reference it returns (`{ t, r, n }`); every participant reads them back through its own
 * `loadMedia`. Such a room also shares `data:` URLs as tokens, so a picture inserted from a
 * `data:` URL leaves the slide as a token instead of its base64 text.
 */

import { decodeBase64, encodeBase64 } from '../../../digest/base64';
import { mayUseOriginBlobUrl } from '../../../opc/picture-url';
import {
	normalizeMimeType,
	resourceKindAccepts,
	type ResourceKind,
} from '../../../opc/safe-resource-url';
import {
	forgetMediaUrl,
	isInlineDataUrl,
	isLocalOnlyUrl,
	mediaIdOf,
	mediaTokenId,
	mediaUrlOf,
	rememberMediaUrl,
} from './collaboration-media-token';
import { referencedMediaIds } from './collaboration-media-scan';
import type { YDeepObserver, YDocLike, YMapLike, YTransactionLike } from './collaboration-sync';

export const YDOC_MEDIA_KEY = 'pptx:media';

/** Half of the largest update a client accepts, leaving the other half for the slides. */
export const MAX_SHARED_MEDIA_BYTES = 16 * 1024 * 1024;

/**
 * The budget of a peer-to-peer (y-webrtc) room. y-webrtc sends a joiner the whole room in one
 * data channel message, and Chromium refuses a message over 256 KiB, so media get half of it.
 */
export const MAX_PEER_TO_PEER_MEDIA_BYTES = 128 * 1024;

export interface CollaborationMediaOptions {
	/**
	 * The playable URL this page resolved for an embedded audio or video part (the binding's
	 * `mediaDataUrls`), so a media element that names only its part can share its bytes.
	 */
	localMediaUrl?: ((path: string) => string | undefined) | undefined;
	/** The room's media budget; {@link MAX_SHARED_MEDIA_BYTES} unless the transport needs less. */
	maxBytes?: number | undefined;
	/**
	 * Store media outside the room. Called once per new file this page shares; the room keeps
	 * only the returned reference, which every participant passes to its `loadMedia`. Return
	 * `undefined` (or reject) to put the bytes in the room instead.
	 */
	storeMedia?: ((media: HostMedia) => Promise<string | undefined>) | undefined;
	/**
	 * Read back media a participant's `storeMedia` stored. `reference` comes from the room, so
	 * check that this user may read it. Return `undefined` (or reject) when it cannot be read.
	 */
	loadMedia?: ((reference: string, type: string) => Promise<Uint8Array | undefined>) | undefined;
	/**
	 * Show media read from the room through `data:` URLs instead of `blob:` URLs, for pages
	 * whose content security policy does not let them read their own `blob:` URLs back (for
	 * example to save the deck).
	 */
	preferDataUrls?: boolean | undefined;
}

/** A file `storeMedia` is asked to keep. */
export interface HostMedia {
	readonly bytes: Uint8Array;
	readonly type: string;
}

/** The longest reference a room entry may hold. */
export const MAX_MEDIA_REFERENCE_LENGTH = 2048;

/** What a media token stands for here. */
export type MediaResolution =
	| { readonly url: string }
	| { readonly missing: 'pending' | 'withheld' | 'invalid' };

export interface CollaborationMedia {
	/** Set the given options; options left out keep their value. */
	configure: (options: CollaborationMediaOptions) => void;
	/** The page-local URL that plays the media part `path`, when this page has one. */
	localMediaUrl: (path: string) => string | undefined;
	resolve: (id: string) => MediaResolution;
	/**
	 * Whether `url` may stay in a field of `kind`: a URL this page made for the room's bytes of
	 * a fitting type, or a media token whose bytes have not arrived (or were too large to send).
	 */
	accepts: (url: unknown, kind: ResourceKind) => boolean;
	/** Whether `url` is a page-local URL this page made or minted from the room. */
	ownsUrl: (url: string) => boolean;
	/** Put the bytes of media `ids` in the room, in transactions tagged `origin`. */
	upload: (ids: Iterable<string>, origin: unknown) => Promise<void>;
	/** Call `onChange` when the room's media change, or media stored outside it arrive. */
	observe: (onChange: YDeepObserver) => () => void;
	/**
	 * Which `data:` URLs a write to this room shares as tokens, or `undefined` when none are
	 * (the host does not store media). A `data:` URL the room already holds as text stays text.
	 */
	dataUrlSharing: () => ((url: string) => boolean) | undefined;
	/** Note a `data:` URL read from the room as text, so writing it back keeps it as text. */
	noteInlineDataUrl: (url: string) => void;
}

/** The origin of the change reported when media stored outside the room have been read. */
export const HOST_MEDIA_LOADED_ORIGIN = 'pptx-viewer:host-media-loaded';

interface MediaEntry {
	readonly t: string;
	readonly b?: Uint8Array;
	readonly n?: number;
	readonly r?: string;
}

interface ObservableMap extends YMapLike {
	observe?: (handler: (event: unknown, transaction: YTransactionLike) => void) => void;
	unobserve?: (handler: (event: unknown, transaction: YTransactionLike) => void) => void;
}

const readEntry = (value: unknown): MediaEntry | 'invalid' | undefined => {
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
		return b === undefined && r.length > 0 && r.length <= MAX_MEDIA_REFERENCE_LENGTH
			? { t: type, r }
			: 'invalid';
	}
	return b === undefined && typeof n === 'number' ? { t: type, n } : 'invalid';
};

const entrySize = (value: unknown): number => {
	const entry = readEntry(value);
	return typeof entry === 'object' ? (entry.b?.length ?? 0) : 0;
};

const isPlayable = (type: string): boolean => /^(?:audio|video)\//u.test(type);

/**
 * A URL of this page for `bytes`: a `blob:` URL for a raster picture, audio or video (types a
 * browser shows inertly when the URL is opened on its own), a `data:` URL for anything else,
 * whose origin is opaque.
 */
function localUrlFor(bytes: Uint8Array, type: string, preferDataUrl = false): string {
	const url = globalThis.URL as { createObjectURL?: (blob: Blob) => string } | undefined;
	if (
		!preferDataUrl &&
		typeof url?.createObjectURL === 'function' &&
		typeof globalThis.Blob === 'function' &&
		(mayUseOriginBlobUrl(type) || isPlayable(type))
	) {
		return url.createObjectURL(new Blob([bytes.slice()], { type }));
	}
	return `data:${type};base64,${encodeBase64(bytes)}`;
}

async function readLocalUrl(url: string): Promise<{ bytes: Uint8Array; type: string }> {
	if (isInlineDataUrl(url)) {
		// Decoded here: a page may not be allowed to request even its own `data:` URLs.
		const bytes = decodeBase64(url.slice(url.indexOf(',') + 1));
		if (!bytes) throw new Error('Expected base64 media');
		return {
			bytes,
			type: normalizeMimeType(url.slice(5, url.indexOf(';'))) ?? 'application/octet-stream',
		};
	}
	const address = new URL(url);
	if (address.protocol !== 'blob:') throw new Error('Expected a local media blob URL');
	const blob = await (await fetch(address, { redirect: 'error' })).blob();
	return {
		bytes: new Uint8Array(await blob.arrayBuffer()),
		type: normalizeMimeType(blob.type.split(';', 1)[0]) ?? 'application/octet-stream',
	};
}

const bridges = new WeakMap<YDocLike, CollaborationMedia>();

/** The media of `doc`'s room as this page sees them (one per document). */
export function collaborationMedia(doc: YDocLike): CollaborationMedia {
	let media = bridges.get(doc);
	if (!media) {
		media = createCollaborationMedia(doc);
		bridges.set(doc, media);
	}
	return media;
}

/** Set how `doc`'s room media are shared and shown in this viewer. */
export function configureCollaborationMedia(
	doc: YDocLike,
	options: CollaborationMediaOptions,
): void {
	collaborationMedia(doc).configure(options);
}

function createCollaborationMedia(doc: YDocLike): CollaborationMedia {
	const map = (): ObservableMap => doc.getMap(YDOC_MEDIA_KEY) as ObservableMap;
	const minted = new Map<string, { url: string; type: string }>();
	const mintedTypes = new Map<string, string>();
	const inflight = new Set<string>();
	// Media this page wrote into this room: read back as the URL it was written from.
	const written = new Map<string, string>();
	// Media stored outside the room: being read, or that could not be read on this page.
	const loading = new Set<string>();
	const unreadable = new Set<string>();
	const listeners = new Set<YDeepObserver>();
	// `data:` URLs read from this room as text.
	const inline = new Set<string>();
	const sharesDataUrl = (url: string): boolean => !inline.has(url);
	let destroyed = false;
	let options: CollaborationMediaOptions = {};

	const destroyable = doc as { on?: (event: string, handler: () => void) => void };
	destroyable.on?.('destroy', () => {
		destroyed = true;
		listeners.clear();
		inline.clear();
		for (const { url } of minted.values()) {
			forgetMediaUrl(url);
			if (isLocalOnlyUrl(url)) {
				globalThis.URL?.revokeObjectURL?.(url);
			}
		}
		minted.clear();
		mintedTypes.clear();
	});

	const mint = (id: string, bytes: Uint8Array, type: string): string => {
		const url = localUrlFor(bytes, type, options.preferDataUrls === true);
		minted.set(id, { url, type });
		mintedTypes.set(url, type);
		rememberMediaUrl(url, id, true);
		return url;
	};

	// Read media stored outside the room once; tell observers when they can be drawn.
	const load = (id: string, reference: string, type: string): void => {
		const read = options.loadMedia;
		if (!read || loading.has(id) || unreadable.has(id)) {
			return;
		}
		loading.add(id);
		void (async () => {
			try {
				const bytes = await read(reference, type);
				if (destroyed || minted.has(id)) {
					return;
				}
				if (!(bytes instanceof Uint8Array) || bytes.length === 0) {
					unreadable.add(id);
					return;
				}
				mint(id, bytes, type);
			} catch {
				unreadable.add(id);
				return;
			} finally {
				loading.delete(id);
			}
			for (const listener of [...listeners]) {
				listener(undefined, { origin: HOST_MEDIA_LOADED_ORIGIN });
			}
		})();
	};

	// The reference `storeMedia` keeps these bytes under, or `undefined` to keep the bytes.
	const store = async (bytes: Uint8Array, type: string): Promise<string | undefined> => {
		try {
			const reference = await options.storeMedia?.({ bytes, type });
			return typeof reference === 'string' &&
				reference.length > 0 &&
				reference.length <= MAX_MEDIA_REFERENCE_LENGTH
				? reference
				: undefined;
		} catch {
			return undefined;
		}
	};

	const put = (
		id: string,
		bytes: Uint8Array,
		type: string,
		origin: unknown,
		reference?: string,
	): void => {
		doc.transact(() => {
			const entries = map();
			if (entries.get(id) !== undefined) {
				return;
			}
			const used = referencedMediaIds(doc);
			const unused: string[] = [];
			let total = 0;
			entries.forEach((value, key) => {
				if (used && !used.has(key)) {
					unused.push(key);
				} else {
					total += entrySize(value);
				}
			});
			for (const key of unused) {
				entries.delete(key);
			}
			entries.set(
				id,
				reference !== undefined
					? { t: type, r: reference, n: bytes.length }
					: total + bytes.length > (options.maxBytes ?? MAX_SHARED_MEDIA_BYTES)
						? { t: type, n: bytes.length }
						: { t: type, b: bytes },
			);
		}, origin);
	};

	return {
		configure(next) {
			options = { ...options, ...next };
		},
		localMediaUrl(path) {
			const url = options.localMediaUrl?.(path);
			return isLocalOnlyUrl(url) ? url : undefined;
		},
		resolve(id) {
			const known = minted.get(id)?.url ?? written.get(id);
			if (known !== undefined) {
				return { url: known };
			}
			const entry = readEntry(map().get(id));
			if (entry === undefined) {
				return { missing: 'pending' };
			}
			if (entry === 'invalid') {
				return { missing: 'invalid' };
			}
			if (entry.r !== undefined) {
				// Stored outside the room: drawn once this page has read it back.
				load(id, entry.r, entry.t);
				return { missing: 'pending' };
			}
			if (!entry.b) {
				return { missing: 'withheld' };
			}
			return { url: mint(id, entry.b, entry.t) };
		},
		accepts(url, kind) {
			if (typeof url !== 'string') {
				return false;
			}
			if (mediaTokenId(url) !== undefined) {
				return true;
			}
			const type = mintedTypes.get(url);
			if (type !== undefined) {
				return resourceKindAccepts(kind, type);
			}
			return isLocalOnlyUrl(url) && mediaIdOf(url) !== undefined;
		},
		ownsUrl(url) {
			return mediaIdOf(url) !== undefined;
		},
		async upload(ids, origin) {
			const pending = [...ids];
			for (const id of pending) {
				const url = mediaUrlOf(id);
				if (url !== undefined && !written.has(id)) {
					written.set(id, url);
				}
			}
			for (const id of pending) {
				const url = written.get(id);
				if (url === undefined || inflight.has(id) || map().get(id) !== undefined) {
					continue;
				}
				inflight.add(id);
				try {
					const { bytes, type } = await readLocalUrl(url);
					if (bytes.length > 0) {
						const reference = options.storeMedia ? await store(bytes, type) : undefined;
						if (!destroyed) {
							put(id, bytes, type, origin, reference);
						}
					}
				} catch {
					// The URL was revoked or cannot be read: there is nothing to share.
				} finally {
					inflight.delete(id);
				}
			}
		},
		observe(onChange) {
			const entries = map();
			const handler = (_event: unknown, transaction: YTransactionLike): void =>
				onChange(undefined, transaction);
			const listener: YDeepObserver = (events, transaction) => onChange(events, transaction);
			entries.observe?.(handler);
			listeners.add(listener);
			return () => {
				entries.unobserve?.(handler);
				listeners.delete(listener);
			};
		},
		dataUrlSharing() {
			return options.storeMedia === undefined ? undefined : sharesDataUrl;
		},
		noteInlineDataUrl(url) {
			if (options.storeMedia !== undefined) {
				inline.add(url);
			}
		},
	};
}
