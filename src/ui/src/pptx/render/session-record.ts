import { sameBytes } from 'ooxml-core/opc';
import type { SessionDeck } from './session-restore';
import { secureRandomToken } from './secure-random';
import { getSessionTabId } from './session-tab';

/** IndexedDB database name. Kept identical across bindings. */
const DB_NAME = 'pptx-viewer-session';
const DB_VERSION = 1;
export const STORE_NAME = 'openDeck';

/** Records older than this are abandoned (the tab that wrote them is gone). */
export const MAX_AGE_MS = 24 * 60 * 60 * 1000;

export interface SessionDeckRecord extends SessionDeck {
	key: string;
	recovered?: boolean;
	version?: string;
	progressive?: string;
}

/** Only the exact source a host chose to remember may add edits to this tab's record. */
interface SessionLink {
	key: string;
	version: string;
	fileName: string;
	draft?: { original: Uint8Array; progressive: string };
	readonly progressive: string | undefined;
	pending?: string;
	sequence: number;
}
let sources = new WeakMap<object, SessionLink>();
let active: SessionLink | undefined;
let revision = 0;

function current(record: Pick<SessionDeckRecord, 'version' | 'key'>): boolean {
	return (
		!!active &&
		record.version === active.version &&
		record.key === active.key &&
		active.key === getSessionTabId()
	);
}

/** A new open or an explicit Forget supersedes any restore still awaiting storage. */
export function watchSession(): () => boolean {
	const started = revision;
	const key = getSessionTabId();
	return () => started === revision && key === getSessionTabId();
}

export function forgetSession(): () => boolean {
	revision++;
	active = undefined;
	sources = new WeakMap();
	return watchSession();
}

export function bindSession(
	data: Uint8Array,
	record: Partial<SessionDeckRecord>,
	draft?: SessionLink['draft'],
): SessionLink | undefined {
	const { key, version, fileName, progressive } = record;
	if (
		!key ||
		typeof version !== 'string' ||
		typeof fileName !== 'string' ||
		key !== getSessionTabId()
	)
		return;
	const link: SessionLink = {
		key,
		version,
		fileName,
		sequence: 0,
		get progressive() {
			return this.draft?.progressive;
		},
	};
	if (draft) {
		link.draft = draft;
	} else if (progressive) {
		// A host can retain or modify the returned array. Share the committed draft and
		// its private byte comparison copy between unchanged views of the same source.
		const saved =
			current({ key, version }) && active?.fileName === fileName ? active.draft : undefined;
		link.draft =
			saved?.progressive === progressive && sameBytes(saved.original, data)
				? saved
				: { original: new Uint8Array(data), progressive };
	}
	sources.set(data, link);
	if (!data.byteOffset && data.byteLength === data.buffer.byteLength)
		sources.set(data.buffer, link);
	// After a reload a host may pass the restored bytes straight to the editor.
	active ??= link;
	return link;
}

export function sessionFor(source: unknown): SessionLink | undefined {
	if (!source || typeof source !== 'object') return;
	const alias =
		source instanceof Uint8Array &&
		!source.byteOffset &&
		source.byteLength === source.buffer.byteLength;
	const link = sources.get(source) ?? (alias ? sources.get(source.buffer) : undefined);
	return link?.key === getSessionTabId() ? link : undefined;
}

export function startSession(data: Uint8Array, record: SessionDeckRecord): void {
	const prior = sessionFor(data);
	// A retained source may no longer be in the tab's one storage slot. Restore its
	// source nonce (the draft names it), but always give this opening a new writer.
	let draft: SessionLink['draft'];
	if (
		prior?.draft &&
		prior.key === record.key &&
		prior.fileName === record.fileName &&
		sameBytes(prior.draft.original, record.data)
	) {
		draft = prior.draft;
		record.version = prior.version;
		record.progressive = draft.progressive;
	} else {
		record.version = secureRandomToken(16);
	}
	revision++;
	active = bindSession(data, record, draft);
}

/**
 * Compare and update in one transaction, including the opening's nonce. A slow writer cannot
 * replace a new document, even a second open of the same file in the same millisecond. Failure
 * (including quota) rolls the transaction back to the last usable source and draft together.
 */
export async function writeSessionEdits(
	source: unknown,
	link: SessionLink,
	progressive: string,
	allowed: () => boolean,
): Promise<boolean> {
	const data = toBytes(source);
	if (!data || active !== link || sessionFor(source) !== link || !allowed()) return false;
	// Undo can return to the last committed edit while a different one is still in flight.
	// Only suppress a repeat of the newest request, or of the stored edit when no write runs.
	if ((link.pending ?? link.progressive) === progressive) return false;
	const sequence = ++link.sequence;
	link.pending = progressive;
	const timestamp = Date.now();
	try {
		const db = await openDb();
		return await new Promise<boolean>((resolve) => {
			const tx = db.transaction(STORE_NAME, 'readwrite');
			const store = tx.objectStore(STORE_NAME);
			const read = store.get(link.key);
			let written: Uint8Array | undefined;
			read.onsuccess = () => {
				const record = read.result as SessionDeckRecord | undefined;
				const bytes = toBytes(record?.data);
				if (
					!record ||
					!bytes ||
					active !== link ||
					record.version !== link.version ||
					record.progressive !== link.progressive ||
					record.fileName !== link.fileName ||
					!sameBytes(bytes, data) ||
					!current(link) ||
					link.sequence !== sequence
				)
					return;
				try {
					if (!allowed()) return;
					store.put({ ...record, timestamp, progressive });
					written = bytes;
				} catch {
					tx.abort();
				}
			};
			tx.oncomplete = () => {
				db.close();
				if (written && active === link) {
					if (link.draft) link.draft.progressive = progressive;
					else link.draft = { original: written, progressive };
				}
				resolve(!!written && active === link);
			};
			tx.onabort = tx.onerror = () => {
				db.close();
				resolve(false);
			};
		});
	} catch {
		return false;
	} finally {
		if (link.sequence === sequence) delete link.pending;
	}
}

// ---------------------------------------------------------------------------
// Internal helpers
// ---------------------------------------------------------------------------

export function hasIndexedDb(): boolean {
	return typeof indexedDB !== 'undefined';
}

export function openDb(): Promise<IDBDatabase> {
	return new Promise((resolve, reject) => {
		const request = indexedDB.open(DB_NAME, DB_VERSION);
		request.onupgradeneeded = () => {
			const db = request.result;
			if (!db.objectStoreNames.contains(STORE_NAME)) {
				db.createObjectStore(STORE_NAME, { keyPath: 'key' });
			}
		};
		request.onsuccess = () => resolve(request.result);
		request.onerror = () => reject(request.error);
	});
}

/** Normalise a stored `data` field back to bytes, or `null` if unusable. */
export function toBytes(value: unknown): Uint8Array | null {
	if (value instanceof Uint8Array) {
		return value;
	}
	if (value instanceof ArrayBuffer) {
		return new Uint8Array(value);
	}
	return null;
}

/** Only abandoned sessions are eligible for eviction, even under quota pressure. */
export function writeRecord(record: SessionDeckRecord): Promise<boolean> {
	const owner = active;
	return openDb().then(
		(db) =>
			new Promise<boolean>((resolve, reject) => {
				if (owner !== active || !current(record)) {
					db.close();
					resolve(false);
					return;
				}
				const tx = db.transaction(STORE_NAME, 'readwrite');
				const store = tx.objectStore(STORE_NAME);
				const cutoff = Date.now() - MAX_AGE_MS;
				const cursorReq = store.openCursor();
				cursorReq.onsuccess = () => {
					const cursor = cursorReq.result;
					if (!cursor) {
						return;
					}
					const value = cursor.value as Partial<SessionDeckRecord>;
					const stale = typeof value.timestamp !== 'number' || value.timestamp < cutoff;
					if (value.key !== record.key && stale) {
						cursor.delete();
					}
					cursor.continue();
				};
				store.put(record);
				tx.oncomplete = () => {
					db.close();
					resolve(true);
				};
				tx.onerror = () => {
					db.close();
					reject(tx.error);
				};
				tx.onabort = tx.onerror;
			}),
	);
}
