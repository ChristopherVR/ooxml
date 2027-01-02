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
 * was too large to share, and so is the one who added it. Entries no slide refers to any more
 * are removed before new bytes are added.
 *
 * A file inserted at this page (a `data:` URL), and what an element pasted from another file
 * brings along (its carried parts), counts too. It is text of the slide while the budget has room
 * for that text, a clip is always sent as bytes, and what does not fit is not sent; a later write
 * tries it again.
 *
 * Linked content (a picture or video at an `http(s)` URL) is never fetched and re-sent: it
 * stays a link in the room, and each viewer decides where it draws the deck whether its
 * browser may request it (Enable Content, `allowExternalContent`).
 *
 * Host storage. A host that keeps files in its own storage can set `storeMedia` and
 * `loadMedia`. New bytes are then given to `storeMedia`, and the room keeps only the
 * reference it returns (`{ t, r, n }`); every participant reads them back through its own
 * `loadMedia`. Such a room also shares `data:` URLs as tokens, so a picture inserted from a
 * `data:` URL leaves the slide as a token instead of its base64 text. The budget is about what the
 * room itself has to carry: a file the host keeps is a reference there and costs nothing. Carried
 * parts are markup of the slide, never given to the host, and count in every room.
 */

import {
	parseDataUrlHeader,
	resourceKindAccepts,
	type ResourceKind,
} from '../../../opc/safe-resource-url';
import type { Allowance } from '../../core/carried/display';
import { isClipUrl } from '../../core/utils/shared-file-size';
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
import { filesInUse, MAX_UNCOUNTED_FILE } from './collaboration-media-scan';
import {
	type DataUrlIds,
	forgetMediaUrl,
	type HeldFile,
	isInlineDataUrl,
	isLocalOnlyUrl,
	isMediaDisplayUrl,
	mediaDisplayUrl,
	mediaIdOf,
	mediaTokenId,
	mediaUrlOf,
	newMediaId,
	rememberMediaUrl,
} from './collaboration-media-token';
import type { YDeepObserver, YDocLike, YMapLike, YTransactionLike } from './collaboration-sync';

export { MAX_MEDIA_REFERENCE_LENGTH, MAX_SHARED_MEDIA_BYTES } from './collaboration-media-entry';

export const YDOC_MEDIA_KEY = 'pptx:media';
/** The parts of the original file that somebody lacks (`collaboration-parts.ts`). */
export const YDOC_PARTS_KEY = 'pptx:parts';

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
	/** Require successful host storage before sharing new media. Existing room media still reads normally. */
	storage?: 'host-only' | undefined;
	/**
	 * Store media outside the room. Called once per new file this page shares; the room keeps
	 * only the returned reference, which every participant passes to its `loadMedia`. Return
	 * `undefined` (or reject) to put the bytes in the room instead, unless `storage` is
	 * `host-only`. Without `host-only`, the slide holds the file's token while this runs.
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
	 * Show media read from the room through `data:` URLs instead of `blob:` URLs.
	 * The export snapshot uses the bytes of room media independently of this display setting.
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
	/** `unsent`: this page has the file, the others do not, because it was too large to send. */
	| { readonly url: string; readonly type?: string; readonly unsent?: true | undefined }
	| { readonly missing: 'pending' | 'withheld' | 'unreadable' | 'invalid' };

export interface CollaborationMedia {
	/** Set the given options; options left out keep their value. */
	configure: (options: CollaborationMediaOptions) => void;
	/** The page-local URL that plays the media part `path`, when this page has one. */
	localMediaUrl: (path: string) => string | undefined;
	/** Resolve for display (optionally preserving source identity), or for the package writer. */
	resolve: (id: string, forExport?: boolean, preserveSource?: boolean) => MediaResolution;
	/** The carried parts a token stands for: they were too large to send, so only their author has them. */
	resolveParts: (id: string) => MediaResolution;
	/**
	 * Whether `url` may stay in a field of `kind`: a URL this page made for the room's bytes of
	 * a fitting type, or a media token whose bytes have not arrived (or were too large to send).
	 */
	accepts: (url: unknown, kind: ResourceKind) => boolean;
	/** Whether `url` is a page-local URL this page made or minted from the room. */
	ownsUrl: (url: string) => boolean;
	/** Put the bytes of media `ids` in the room, in transactions tagged `origin`. */
	upload: (ids: Iterable<string>, origin: unknown) => Promise<void>;
	/** Whether new media must be staged before a write. */
	requiresHostStorage: () => boolean;
	/** Upload new media without changing the shared document. */
	prepareHosted: (ids: Iterable<string>, signal?: AbortSignal) => Promise<void>;
	/** Verify readiness before editing the slides. */
	assertHosted: (ids: Iterable<string>) => void;
	/** Add staged references inside the same transaction that writes the slides. */
	publishHosted: (ids: Iterable<string>) => void;
	/** Call `onChange` when the room's media change, or media stored outside it arrive. */
	observe: (onChange: YDeepObserver) => () => void;
	/**
	 * For one write to this room: the media id it shares each file of text under (a `data:` URL,
	 * the parts of a pasted element). One the room already holds as text stays text.
	 */
	dataUrlIds: () => DataUrlIds;
	/**
	 * Identifies this room for text runs, which remember the source of their files; `undefined`
	 * while no file here goes by another name than its text.
	 */
	textRoom: () => object | undefined;
	/** Whether new `data:` URLs are shared as tokens (the host stores media). */
	sharesDataUrls: () => boolean;
	/** Note a `data:` URL read from the room as text, so writing it back keeps it as text. */
	noteInlineDataUrl: (url: string) => void;
	/** What the room still takes; `undefined` while no viewer shows it. */
	space: () => Allowance | undefined;
	/** Have every viewer of the room read its slides again: what is known of their files changed. */
	readAgain: () => void;
}

/**
 * The origin of the change reported when media stored outside the room were read, or failed, and
 * when a file of this page was not sent.
 */
export const HOST_MEDIA_LOADED_ORIGIN = 'pptx-viewer:host-media-loaded';

/** Stop waiting on storage without letting a later rejection escape. */
async function waitForHostedMedia(stage: Promise<void>, signal?: AbortSignal): Promise<void> {
	if (!signal) return stage;
	let abort: (() => void) | undefined;
	try {
		const cancelled = new Promise<never>((_, reject) => {
			abort = () => reject(signal.reason);
			signal.addEventListener('abort', abort, { once: true });
			if (signal.aborted) abort();
		});
		await Promise.race([stage, cancelled]);
	} finally {
		if (abort) signal.removeEventListener('abort', abort);
	}
}

interface ObservableMap extends YMapLike {
	observeDeep?: (handler: (event: unknown, transaction: YTransactionLike) => void) => void;
	unobserveDeep?: (handler: (event: unknown, transaction: YTransactionLike) => void) => void;
}

interface CollaborationMediaBridge extends CollaborationMedia {
	attach: (options: CollaborationMediaOptions) => () => void;
}

const bridges = new WeakMap<YDocLike, CollaborationMediaBridge>();

function mediaBridge(doc: YDocLike): CollaborationMediaBridge {
	let media = bridges.get(doc);
	if (!media) {
		media = createCollaborationMedia(doc);
		bridges.set(doc, media);
	}
	return media;
}

/** The media of `doc`'s room as this page sees them (one per document). */
export function collaborationMedia(doc: YDocLike): CollaborationMedia {
	return mediaBridge(doc);
}

/** @internal Install a viewer overlay for the lifetime of one attachment. */
export function attachCollaborationMedia(
	doc: YDocLike,
	options: CollaborationMediaOptions,
): () => void {
	return mediaBridge(doc).attach(options);
}

/** Set how `doc`'s room media are shared and shown in this viewer. */
export function configureCollaborationMedia(
	doc: YDocLike,
	options: CollaborationMediaOptions,
): void {
	collaborationMedia(doc).configure(options);
}

function createCollaborationMedia(doc: YDocLike): CollaborationMediaBridge {
	const map = (): ObservableMap => doc.getMap(YDOC_MEDIA_KEY) as ObservableMap;
	const minted = new Map<string, { url: string; entry: object; hostRead: boolean }>();
	// Keep exact-entry payloads independent of display URLs. An export can encode one
	// without registering a URL as a source for collaboration writes.
	const payloads = new WeakMap<object, { bytes: Uint8Array; dataUrl?: string }>();
	let hasExportDataUrls = false;
	const publishedByThisPage = new Map<string, unknown>();
	const mintedTypes = new Map<string, string>();
	const inflight = new Set<string>();
	// Media this page wrote into this room: read back as the URL it was written from.
	const written = new Map<string, string>();
	// References this page stored itself can be reused by its local edit history.
	const hosted = new Map<string, MediaEntry>();
	// Never upload bytes this page read via a reference supplied by a peer, even if the entry is removed.
	const downloaded = new Set<string>();
	const received = new Map<string, { entry: unknown; reference: MediaEntry }>();
	const retained = (id: string) => received.get(id)?.reference ?? hosted.get(id);
	const invalidateReplacedReferences = (): void => {
		for (const [id, { entry, reference }] of received) {
			const current = map().get(id);
			if (current !== undefined && current !== entry && current !== reference) {
				received.delete(id);
			}
		}
	};
	let unobserveReferences: (() => void) | undefined;
	const staged = new Map<string, MediaEntry>();
	const preparing = new Map<string, Promise<void>>();
	let storageRevision = 0;
	const listeners = new Set<YDeepObserver>();
	// `data:` URLs this room holds as text.
	const inline = new Set<string>();
	// Files of this page that would not fit as text, and that no host keeps.
	const refused = new Set<string>();
	const textRoom = {};
	// `data:` URLs shared as tokens. Equal files have equal URLs, so unlike `blob:` URLs they are
	// kept per document, and one URL can stand for several ids.
	const dataUrlById = new Map<string, string>();
	const idByDataUrl = new Map<string, string>();
	// Nested display values must retain source identity through cloning and reordering.
	const displayById = new Map<string, { source: string; url: string }>();
	const idByDisplay = new Map<string, string>();
	let hasStrictViewer = false;
	let destroyed = false;
	let options: CollaborationMediaOptions = {};
	let coreOptions: CollaborationMediaOptions = {};
	const attachments = new Set<CollaborationMediaOptions>();

	// The smallest id wins, so participants that hold equal files agree on the one they write.
	const linkDataUrl = (url: string, id: string): void => {
		dataUrlById.set(id, url);
		const known = idByDataUrl.get(url);
		if (known === undefined || id < known) {
			idByDataUrl.set(url, id);
		}
	};
	const backing = (id: string): 'host' | 'room' | undefined => {
		const entry = readEntry(map().get(id) ?? retained(id));
		if (typeof entry !== 'object') return undefined;
		return entry.r !== undefined ? 'host' : entry.b !== undefined ? 'room' : undefined;
	};
	/** The token that stands for a `data:` URL already, `previousId` being the one of its place. */
	const tokenOf = (url: string, previousId?: string): string | undefined => {
		const known = idByDataUrl.get(url);
		if (previousId !== undefined && previousId !== known) {
			if (dataUrlById.get(previousId) === url && known !== undefined) {
				// Preserve the current storage kind, without changing how equal files
				// already using the same kind converge on one token.
				const previousBacking = backing(previousId);
				if (previousBacking !== undefined && previousBacking !== backing(known)) return previousId;
			} else {
				// A writer-ready URL can restore its current token, never select one
				// for a different slot just because the bytes happen to match.
				const entry = map().get(previousId);
				if (typeof entry === 'object' && entry !== null && payloads.get(entry)?.dataUrl === url) {
					return previousId;
				}
			}
		}
		return known;
	};

	const budget = (): number => options.maxBytes ?? MAX_SHARED_MEDIA_BYTES;
	const bytesUsed = (files = filesInUse(doc)): number => {
		let total = files.text;
		doc.getMap(YDOC_PARTS_KEY).forEach((value) => {
			total += (value as { length?: number } | undefined)?.length ?? 0;
		});
		map().forEach((value, key) => {
			total += files.ids.has(key) ? entrySize(value) : 0;
		});
		return total;
	};
	/**
	 * Take layouts out of the room when `size` more bytes fit without them: whoever still needs one
	 * asks for it again. Gives how much that was.
	 */
	const dropLayouts = (size: number, used: number): number => {
		const parts = doc.getMap(YDOC_PARTS_KEY);
		const layouts: string[] = [];
		let freed = 0;
		parts.forEach((value, key) => {
			if (!key.startsWith('c:') || !(value instanceof Uint8Array)) return;
			layouts.push(key);
			freed += value.length;
		});
		if (used + size <= budget() || used + size - freed > budget()) return 0;
		doc.transact(() => layouts.forEach((key) => parts.delete(key)));
		return freed;
	};
	const hostStoresFiles = (): boolean =>
		options.storeMedia !== undefined || options.storage === 'host-only';

	const dataUrlIds = (): DataUrlIds => {
		// The files of one write are added up here: the room shows those of a new slide at its end.
		// Counted twice at worst, never left out: the next write puts too much right.
		let used: number | undefined;
		let added = 0;
		const idOf = (url: string, held?: HeldFile): string | undefined => {
			if (isMediaDisplayUrl(url)) return idByDisplay.get(url);
			const isInline = inline.has(url);
			const isHeld = held ? held.takes(url) : isInline;
			// In a strict viewer every token of a nested file has a display URL, so this is text.
			const isText =
				held?.current === url || (hasStrictViewer && held?.isNested !== false && isInline);
			if (!isText) {
				const token = tokenOf(url, mediaTokenId(held?.current));
				if (token !== undefined && !refused.has(token)) return token;
			}
			const isCounted = url.length > MAX_UNCOUNTED_FILE;
			if (isHeld) {
				// Counted where it is now, before that place goes.
				if (held?.isMoved && isCounted) used ??= bytesUsed();
				return undefined;
			}
			const isBase64 = isInlineDataUrl(url);
			if (options.storage === 'host-only' && url.startsWith('data:') && !isBase64 && !isInline) {
				throw new Error('Unsupported collaboration media URL');
			}
			const canStore = isBase64 && hostStoresFiles();
			if (!canStore || isInline) {
				if (!isCounted) return undefined;
				if (!(isBase64 && isClipUrl(url))) {
					used ??= bytesUsed();
					const replaced = held?.replaced ?? 0;
					const size = url.length - (replaced > MAX_UNCOUNTED_FILE ? replaced : 0);
					used -= dropLayouts(size, used + added);
					if (used + added + size <= budget()) {
						added += size;
						inline.add(url);
						return undefined;
					}
				}
			}
			let id = idByDataUrl.get(url);
			if (canStore && id !== undefined && refused.has(id)) {
				// The host keeps it now. The others know the refused one as too large.
				idByDataUrl.delete(url);
				id = undefined;
			}
			id ??= newMediaId();
			if (!canStore && !(isBase64 && isClipUrl(url))) refused.add(id);
			linkDataUrl(url, id);
			return id;
		};
		return Object.assign(idOf, { room: roomOfText() });
	};
	const roomOfText = (): object | undefined =>
		hostStoresFiles() || idByDataUrl.size > 0 || idByDisplay.size > 0 || hasExportDataUrls
			? textRoom
			: undefined;

	const destroyable = doc as { on?: (event: string, handler: () => void) => void };
	destroyable.on?.('destroy', () => {
		destroyed = true;
		reader.dispose();
		unobserveReferences?.();
		received.clear();
		listeners.clear();
		inline.clear();
		refused.clear();
		dataUrlById.clear();
		idByDataUrl.clear();
		displayById.clear();
		idByDisplay.clear();
		staged.clear();
		preparing.clear();
		attachments.clear();
		for (const url of mintedTypes.keys()) {
			if (isLocalOnlyUrl(url)) {
				forgetMediaUrl(url);
				globalThis.URL?.revokeObjectURL?.(url);
			}
		}
		minted.clear();
		mintedTypes.clear();
	});

	const mint = (
		id: string,
		bytes: Uint8Array,
		type: string,
		entry: object,
		hostRead = false,
	): string => {
		const url = localUrlFor(bytes, type, options.preferDataUrls === true);
		minted.set(id, { url, entry, hostRead });
		mintedTypes.set(url, type);
		if (isLocalOnlyUrl(url)) {
			rememberMediaUrl(url, id);
		} else {
			linkDataUrl(url, id);
		}
		return url;
	};

	const sourceDisplay = (id: string, source: string): string => {
		if (!hasStrictViewer || !isInlineDataUrl(source)) return source;
		const cached = displayById.get(id);
		if (cached?.source === source) return cached.url;
		const url = mediaDisplayUrl(source);
		displayById.set(id, { source, url });
		// Unlike authored data URLs, these aliases are not a source for an upload.
		idByDisplay.set(url, id);
		return url;
	};

	const readAgain = (): void => {
		for (const listener of [...listeners]) {
			listener(undefined, { origin: HOST_MEDIA_LOADED_ORIGIN });
		}
	};
	const reader = createHostMediaReader((id, bytes, { entry, reference, type }) => {
		const key = entry as object; // Host reads start only for validated room entries.
		if (map().get(id) === entry && !payloads.has(key)) {
			downloaded.add(id);
			if (!unobserveReferences) {
				const entries = map();
				entries.observeDeep?.(invalidateReplacedReferences);
				unobserveReferences = () => entries.unobserveDeep?.(invalidateReplacedReferences);
			}
			received.set(id, { entry, reference: { t: type, r: reference, n: bytes.length } });
			payloads.set(key, { bytes: bytes.slice() });
		}
	}, readAgain);

	// The reference `storeMedia` keeps these bytes under, or `undefined` to keep the bytes.
	const store = async (bytes: Uint8Array, type: string): Promise<string | undefined> => {
		try {
			const reference = await options.storeMedia?.({ bytes, type });
			return isMediaReference(reference) ? reference : undefined;
		} catch {
			return undefined;
		}
	};

	const isUnsent = (entry: ReturnType<typeof readEntry>): boolean =>
		typeof entry === 'object' && !entry.b && entry.r === undefined;
	const put = (id: string, entry: MediaEntry, origin: unknown): void => {
		doc.transact(() => {
			const entries = map();
			if (entries.get(id) !== undefined) {
				return;
			}
			const files = filesInUse(doc);
			const unused: string[] = [];
			entries.forEach((_value, key) => {
				if (!files.ids.has(key)) {
					unused.push(key);
				}
			});
			for (const key of unused) {
				entries.delete(key);
			}
			const size = entry.b?.length ?? 0;
			const used = bytesUsed(files);
			const fits = size === 0 || used - dropLayouts(size, used) + size <= budget();
			const stored = fits ? entry : { t: entry.t, n: size };
			publishedByThisPage.set(id, stored);
			entries.set(id, stored);
		}, origin);
	};

	const hasPublished = (id: string): boolean => {
		const entry = readEntry(map().get(id));
		return typeof entry === 'object' && (entry.r !== undefined || entry.b !== undefined);
	};
	const stage = async (id: string): Promise<void> => {
		if (destroyed) throw new Error('Collaboration document is closed');
		// Too large for the room, and nothing the host is asked to keep.
		if (refused.has(id)) return;
		if (hasPublished(id) || retained(id) || staged.has(id)) return;
		const current = preparing.get(id);
		if (current) return current;
		const source = dataUrlById.get(id) ?? mediaUrlOf(id);
		const upload = options.storeMedia;
		const revision = storageRevision;
		if (!source || !upload || downloaded.has(id)) {
			throw new Error('Collaboration media needs host storage');
		}
		const request = (async () => {
			const { bytes, type } = await readLocalUrl(source);
			if (bytes.length === 0) throw new Error('Collaboration media is empty');
			if (destroyed || revision !== storageRevision) {
				throw new Error('Collaboration media storage changed');
			}
			const reference = await upload({ bytes, type });
			if (!isMediaReference(reference) || destroyed || revision !== storageRevision) {
				throw new Error('Collaboration media was not stored for this room');
			}
			const entry = { t: type, r: reference, n: bytes.length };
			payloads.set(entry, { bytes });
			staged.set(id, entry);
		})();
		preparing.set(id, request);
		try {
			await request;
		} finally {
			if (preparing.get(id) === request) preparing.delete(id);
		}
	};
	const requiresHostStorage = () => options.storage === 'host-only';
	const applyOptions = (): void => {
		const previous = options;
		const viewers = [...attachments].reverse();
		const host = viewers.find((viewer) => viewer.storage === 'host-only');
		hasStrictViewer = host !== undefined;
		options = {
			...coreOptions,
			...host,
			localMediaUrl: (path) => {
				for (const viewer of viewers) {
					const url = viewer.localMediaUrl?.(path);
					if (isLocalOnlyUrl(url)) return url;
				}
				return coreOptions.localMediaUrl?.(path);
			},
		};
		if (options.storeMedia !== previous.storeMedia || options.storage !== previous.storage) {
			storageRevision++;
			staged.clear();
			preparing.clear();
		}
		if (options.loadMedia !== previous.loadMedia) {
			// An older snapshot may still be serializing its URL. Stop serving the cache entry
			// now, but keep ownership of any minted object URL until the document closes.
			for (const [id, cached] of minted) {
				if (cached.hostRead) {
					minted.delete(id);
					payloads.delete(cached.entry);
				}
			}
			for (const { entry } of received.values()) payloads.delete(entry as object);
			received.clear();
		}
		reader.setLoader(options.loadMedia);
	};

	return {
		requiresHostStorage,
		async prepareHosted(ids, signal) {
			for (const id of ids) {
				signal?.throwIfAborted();
				await waitForHostedMedia(stage(id), signal);
			}
			signal?.throwIfAborted();
		},
		assertHosted(ids) {
			for (const id of ids) {
				if (!hasPublished(id) && !retained(id) && !staged.has(id) && !refused.has(id)) {
					throw new Error('Prepare collaboration media before writing slides');
				}
			}
		},
		publishHosted(ids) {
			for (const id of ids) {
				const prepared = staged.get(id);
				const entry = prepared ?? retained(id);
				if (entry && !hasPublished(id)) {
					map().set(id, entry);
					if (prepared || !received.has(id)) {
						hosted.set(id, entry);
						publishedByThisPage.set(id, entry);
						const source = dataUrlById.get(id) ?? mediaUrlOf(id);
						if (source) written.set(id, source);
					}
				}
				staged.delete(id);
			}
		},
		configure(next) {
			coreOptions = { ...coreOptions, ...next };
			applyOptions();
		},
		attach(viewer) {
			const attachment = { ...viewer };
			attachments.add(attachment);
			applyOptions();
			return () => {
				if (attachments.delete(attachment)) applyOptions();
			};
		},
		localMediaUrl(path) {
			const url = options.localMediaUrl?.(path);
			return isLocalOnlyUrl(url) ? url : undefined;
		},
		resolve(id, forExport, preserveSource) {
			const display = (url: string, unsent = false): MediaResolution => ({
				url: preserveSource && !forExport ? sourceDisplay(id, url) : url,
				...(unsent && { unsent }),
			});
			const current = map().get(id);
			if (!forExport) {
				const cached = minted.get(id);
				if (cached && cached.entry === current) return display(cached.url);
				const known = publishedByThisPage.get(id) === current ? written.get(id) : undefined;
				if (known !== undefined) return display(known, isUnsent(readEntry(current)));
			}
			const entry = readEntry(current);
			if (entry === undefined) {
				return { missing: 'pending' };
			}
			if (entry === 'invalid') {
				return { missing: 'invalid' };
			}
			const key = current as object;
			const payload = payloads.get(key);
			if (forExport) {
				const available = payload ?? (entry.b && { bytes: entry.b });
				if (available) {
					available.dataUrl ??= localUrlFor(available.bytes, entry.t, true);
					payloads.set(key, available);
					hasExportDataUrls = true;
					return { url: available.dataUrl, type: entry.t };
				}
			}
			if (entry.r !== undefined) {
				if (payload) return display(mint(id, payload.bytes, entry.t, key, true));
				// Stored outside the room: drawn once this page has read it back.
				return { missing: reader.request(id, entry.r, entry.t, current) };
			}
			if (!entry.b) {
				return { missing: 'withheld' };
			}
			return display(mint(id, entry.b, entry.t, key));
		},
		resolveParts(id) {
			const parts = refused.has(id) ? written.get(id) : undefined;
			return parts === undefined ? { missing: 'withheld' } : { url: parts, unsent: true };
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
			const isStrict = requiresHostStorage();
			// A strict write has published its media; only what it left out is still to be told.
			const pending = isStrict ? [...ids].filter((id) => refused.has(id)) : [...ids];
			let unsent = false;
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
				const kept = retained(id);
				if (kept) {
					put(id, kept, origin);
					continue;
				}
				if (url === undefined || downloaded.has(id)) {
					continue;
				}
				if (refused.has(id)) {
					const type = parseDataUrlHeader(url)?.mime ?? 'application/octet-stream';
					put(id, { t: type, n: url.length }, origin);
					unsent = true;
					continue;
				}
				const revision = storageRevision;
				inflight.add(id);
				try {
					const { bytes, type } = await readLocalUrl(url);
					if (bytes.length > 0 && !destroyed && revision === storageRevision) {
						const reference = options.storeMedia ? await store(bytes, type) : undefined;
						if (!destroyed && revision === storageRevision && reference !== undefined) {
							const entry = { t: type, r: reference, n: bytes.length };
							payloads.set(entry, { bytes });
							hosted.set(id, entry);
						}
						if (!destroyed && revision === storageRevision && !requiresHostStorage()) {
							put(id, hosted.get(id) ?? { t: type, b: bytes }, origin);
							unsent ||= isUnsent(readEntry(map().get(id)));
						}
					}
				} catch {
					// The URL was revoked or cannot be read: there is nothing to share.
				} finally {
					inflight.delete(id);
				}
			}
			if (unsent) {
				// After the write that is under way here: the slides then say what was not sent.
				await Promise.resolve();
				readAgain();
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
		dataUrlIds,
		readAgain,
		textRoom: roomOfText,
		sharesDataUrls: hostStoresFiles,
		noteInlineDataUrl(url) {
			if (hostStoresFiles() || url.length > MAX_UNCOUNTED_FILE) {
				inline.add(url);
			}
		},
		space() {
			if (listeners.size === 0) return undefined;
			return { left: Math.max(0, budget() - bytesUsed()), hostStoresFiles: hostStoresFiles() };
		},
	};
}
