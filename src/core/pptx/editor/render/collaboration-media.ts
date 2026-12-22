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

import { resourceKindAccepts, type ResourceKind } from '../../../opc/safe-resource-url';
import {
	entrySize,
	isMediaReference,
	localUrlFor,
	MAX_SHARED_MEDIA_BYTES,
	type MediaEntry,
	readEntry,
	readLocalUrl,
} from './collaboration-media-entry';
import { createHostMediaReader } from './collaboration-media-host';
import { referencedMediaIds } from './collaboration-media-scan';
import {
	type DataUrlIds,
	forgetMediaUrl,
	isInlineDataUrl,
	isLocalOnlyUrl,
	mediaIdOf,
	mediaTokenId,
	mediaUrlOf,
	newMediaId,
	rememberMediaUrl,
} from './collaboration-media-token';
import type { YDeepObserver, YDocLike, YMapLike, YTransactionLike } from './collaboration-sync';

export { MAX_MEDIA_REFERENCE_LENGTH, MAX_SHARED_MEDIA_BYTES } from './collaboration-media-entry';

export const YDOC_MEDIA_KEY = 'pptx:media';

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
	 * `undefined` (or reject) to put the bytes in the room instead. The slide holds the file's
	 * token while this runs: if the page closes first, no participant can show the file.
	 */
	storeMedia?: ((media: HostMedia) => Promise<string | undefined>) | undefined;
	/**
	 * Read back media a participant's `storeMedia` stored. Any participant can write any
	 * `reference` into the room, so check that it was stored for this room or deck, as well as
	 * that this user may read it. Return `undefined` (or reject) when it cannot be read: the
	 * slide then carries a `COLLABORATION_MEDIA_UNREADABLE` warning, and the file is tried again
	 * once a different function is configured. A few files are read at a time, so always settle.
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

/** What a media token stands for here. */
export type MediaResolution =
	| { readonly url: string }
	| { readonly missing: 'pending' | 'withheld' | 'unreadable' | 'invalid' };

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
	 * The media id a write to this room shares each `data:` URL under, or `undefined` when it
	 * shares none. A `data:` URL the room already holds as text stays text.
	 */
	dataUrlIds: () => DataUrlIds | undefined;
	/** Whether new `data:` URLs are shared as tokens (the host stores media). */
	sharesDataUrls: () => boolean;
	/** Note a `data:` URL read from the room as text, so writing it back keeps it as text. */
	noteInlineDataUrl: (url: string) => void;
}

/** The origin of the change reported when media stored outside the room were read, or failed. */
export const HOST_MEDIA_LOADED_ORIGIN = 'pptx-viewer:host-media-loaded';

interface ObservableMap extends YMapLike {
	observeDeep?: (handler: (event: unknown, transaction: YTransactionLike) => void) => void;
	unobserveDeep?: (handler: (event: unknown, transaction: YTransactionLike) => void) => void;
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
	// Media the host stores, by id. Their bytes are never shared from here again: any peer can
	// name a file this user may read, then remove its entry so that this page puts it back.
	const hosted = new Map<string, MediaEntry>();
	const listeners = new Set<YDeepObserver>();
	// `data:` URLs read from this room as text.
	const inline = new Set<string>();
	// `data:` URLs shared as tokens. Equal files have equal URLs, so unlike `blob:` URLs they are
	// kept per document, and one URL can stand for several ids.
	const dataUrlById = new Map<string, string>();
	const idByDataUrl = new Map<string, string>();
	let destroyed = false;
	let options: CollaborationMediaOptions = {};

	// The smallest id wins, so participants that hold equal files agree on the one they write.
	const linkDataUrl = (url: string, id: string): void => {
		dataUrlById.set(id, url);
		const known = idByDataUrl.get(url);
		if (known === undefined || id < known) {
			idByDataUrl.set(url, id);
		}
	};
	const dataUrlId = (url: string): string | undefined => {
		const known = idByDataUrl.get(url);
		if (known !== undefined || !options.storeMedia || inline.has(url) || !isInlineDataUrl(url)) {
			return known;
		}
		const id = newMediaId();
		linkDataUrl(url, id);
		return id;
	};

	const destroyable = doc as { on?: (event: string, handler: () => void) => void };
	destroyable.on?.('destroy', () => {
		destroyed = true;
		reader.dispose();
		listeners.clear();
		inline.clear();
		dataUrlById.clear();
		idByDataUrl.clear();
		for (const { url } of minted.values()) {
			if (isLocalOnlyUrl(url)) {
				forgetMediaUrl(url);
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
		if (isLocalOnlyUrl(url)) {
			rememberMediaUrl(url, id);
		} else {
			linkDataUrl(url, id);
		}
		return url;
	};

	const reader = createHostMediaReader(
		(id, bytes, { reference, type }) => {
			hosted.set(id, { t: type, r: reference, n: bytes.length });
			if (!minted.has(id)) {
				mint(id, bytes, type);
			}
		},
		() => {
			for (const listener of [...listeners]) {
				listener(undefined, { origin: HOST_MEDIA_LOADED_ORIGIN });
			}
		},
	);

	// The reference `storeMedia` keeps these bytes under, or `undefined` to keep the bytes.
	const store = async (bytes: Uint8Array, type: string): Promise<string | undefined> => {
		try {
			const reference = await options.storeMedia?.({ bytes, type });
			return isMediaReference(reference) ? reference : undefined;
		} catch {
			return undefined;
		}
	};

	const put = (id: string, entry: MediaEntry, origin: unknown): void => {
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
			const size = entry.b?.length ?? 0;
			const fits = size === 0 || total + size <= (options.maxBytes ?? MAX_SHARED_MEDIA_BYTES);
			entries.set(id, fits ? entry : { t: entry.t, n: size });
		}, origin);
	};

	return {
		configure(next) {
			options = { ...options, ...next };
			reader.setLoader(options.loadMedia);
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
				return { missing: reader.request(id, entry.r, entry.t) };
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
				const url = dataUrlById.get(id) ?? mediaUrlOf(id);
				if (url !== undefined && !written.has(id)) {
					written.set(id, url);
				}
			}
			for (const id of pending) {
				const url = written.get(id);
				if (destroyed || inflight.has(id) || map().get(id) !== undefined) {
					continue;
				}
				const kept = hosted.get(id);
				if (kept) {
					put(id, kept, origin);
					continue;
				}
				if (url === undefined) {
					continue;
				}
				inflight.add(id);
				try {
					const { bytes, type } = await readLocalUrl(url);
					if (bytes.length > 0) {
						const reference = options.storeMedia ? await store(bytes, type) : undefined;
						if (!destroyed && reference !== undefined) {
							hosted.set(id, { t: type, r: reference, n: bytes.length });
						}
						if (!destroyed) {
							put(id, hosted.get(id) ?? { t: type, b: bytes }, origin);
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
			// Deep observers run last, when the slides that show the media can be read safely.
			entries.observeDeep?.(handler);
			listeners.add(listener);
			return () => {
				entries.unobserveDeep?.(handler);
				listeners.delete(listener);
			};
		},
		dataUrlIds() {
			return options.storeMedia || idByDataUrl.size > 0 ? dataUrlId : undefined;
		},
		sharesDataUrls() {
			return options.storeMedia !== undefined;
		},
		noteInlineDataUrl(url) {
			if (options.storeMedia !== undefined) {
				inline.add(url);
			}
		},
	};
}
