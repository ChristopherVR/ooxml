/**
 * session-restore: keep the deck a host app has open across a page refresh.
 *
 * A host (the demo apps, or any embedder) owns the bytes it hands to the
 * viewer, so a plain reload drops them and the user lands back on the file
 * dropzone with their presentation gone. This store remembers the open deck in
 * IndexedDB and hands it back on the next load.
 *
 * Scope is deliberately per-tab: the record is keyed by an id kept in
 * `sessionStorage`, which survives a reload but NOT a new tab. Refreshing
 * restores the deck this tab had open, while a second tab opened on the same
 * origin still starts on the landing page, and two tabs holding different decks
 * never steal each other's content.
 *
 * `restoreSessionDeck` additionally prefers a NEWER autosave snapshot for the
 * same file (see `./autosave-store`), so a refresh mid-edit comes back with the
 * edited deck rather than the pristine bytes that were first opened.
 *
 * Every operation is best-effort: a blocked IndexedDB, a partitioned
 * `sessionStorage`, or an exhausted quota degrades to "no restore", never to a
 * thrown error in the host.
 */

import type { DocumentStorage } from 'ooxml-core/embedding';

import {
	openDb,
	hasIndexedDb,
	toBytes,
	writeRecord,
	STORE_NAME,
	MAX_AGE_MS,
	type SessionDeckRecord,
	startSession,
	bindSession,
	forgetSession,
	sessionFor,
	watchSession,
} from './session-record';
import { getAutosaveSnapshot } from './autosave-store';
import { getSessionTabId } from './session-tab';
import {
	acceptAutosaveRecovery,
	isRecoveredPresentation,
	takeAutosaveRecovery,
} from './autosave-recovery';

export { getSessionTabId } from './session-tab';

/** A deck remembered for the current tab. */
export interface SessionDeck {
	/** File name the deck was opened under, used as the autosave key. */
	fileName: string;
	/** The presentation bytes. */
	data: Uint8Array;
	/** When these bytes were remembered (epoch ms). */
	timestamp: number;
}

// ---------------------------------------------------------------------------
// Public API
// ---------------------------------------------------------------------------

/**
 * Remember `data` as the deck this tab has open, so the next load can restore
 * it. Resolves `false` when the browser refused to store it; callers treat that
 * as "no restore available later", never as an error.
 */
export async function rememberSessionDeck(fileName: string, data: Uint8Array): Promise<boolean> {
	const key = getSessionTabId(true);
	if (!key || !hasIndexedDb() || data.byteLength === 0) {
		return false;
	}
	// Copy: the caller's view may be a slice of a larger buffer, and structured
	// clone would then persist the whole backing store.
	const record: SessionDeckRecord = {
		key,
		fileName,
		data: new Uint8Array(data),
		timestamp: Date.now(),
		...(isRecoveredPresentation(data) && { recovered: true }),
	};
	try {
		startSession(data, record);
		return await writeRecord(record);
	} catch {
		return false;
	}
}

/** The deck remembered for this tab, or `null` when there is nothing to restore. */
export async function loadSessionDeck(): Promise<SessionDeck | null> {
	const current = watchSession();
	const key = getSessionTabId(false);
	if (!key || !hasIndexedDb()) {
		return null;
	}
	try {
		const db = await openDb();
		const record = await new Promise<Partial<SessionDeckRecord> | undefined>((resolve) => {
			const tx = db.transaction(STORE_NAME, 'readonly');
			const request = tx.objectStore(STORE_NAME).get(key);
			request.onsuccess = () => {
				db.close();
				resolve(request.result as Partial<SessionDeckRecord> | undefined);
			};
			request.onerror = () => {
				db.close();
				resolve(undefined);
			};
		});
		if (!current() || !record || record.key !== key || key !== getSessionTabId()) {
			return null;
		}
		const data = toBytes(record.data);
		const timestamp = typeof record.timestamp === 'number' ? record.timestamp : 0;
		if (
			!data ||
			data.byteLength === 0 ||
			!Number.isFinite(timestamp) ||
			Date.now() - timestamp > MAX_AGE_MS
		) {
			return null;
		}
		bindSession(data, record);
		return {
			fileName: typeof record.fileName === 'string' ? record.fileName : '',
			data: record.recovered || record.progressive ? acceptAutosaveRecovery({ data }) : data,
			timestamp,
		};
	} catch {
		return null;
	}
}

/** Forget this tab's deck (the host closed it, or handed the tab to another flow). */
export async function forgetSessionDeck(): Promise<void> {
	const stillClosed = forgetSession();
	const key = getSessionTabId(false);
	if (!key || !hasIndexedDb()) {
		return;
	}
	try {
		const db = await openDb();
		if (!stillClosed()) {
			db.close();
			return;
		}
		await new Promise<void>((resolve) => {
			const tx = db.transaction(STORE_NAME, 'readwrite');
			tx.objectStore(STORE_NAME).delete(key);
			tx.oncomplete = () => {
				db.close();
				resolve();
			};
			tx.onabort = tx.onerror = () => {
				db.close();
				resolve();
			};
		});
	} catch {
		// Best-effort cleanup.
	}
}

/**
 * The deck to reopen on load: this tab's remembered bytes, upgraded to a newer
 * autosave snapshot of the same file when the viewer wrote one after they were
 * remembered. Without that upgrade a refresh mid-edit would silently roll the
 * presentation back to the state it was opened in. Pass the viewer's `storage`
 * when the host keeps the recovery copies.
 */
export async function restoreSessionDeck(
	storage?: DocumentStorage | null,
): Promise<SessionDeck | null> {
	const current = watchSession();
	const deck = await loadSessionDeck();
	if (!current()) return null;
	if (!deck?.fileName) {
		return deck;
	}
	try {
		const snapshot = await getAutosaveSnapshot(deck.fileName, storage);
		const bytes = snapshot ? toBytes(snapshot.data) : null;
		if (
			snapshot?.tabId &&
			snapshot.tabId === getSessionTabId() &&
			bytes &&
			bytes.byteLength > 0 &&
			snapshot.timestamp > deck.timestamp &&
			// A demo remembers the bytes we return immediately. A damaged later snapshot
			// must not erase the last opening that still has the original and its edits.
			(!sessionFor(deck.data)?.progressive || (await opensAsPresentation(bytes)))
		) {
			if (!current()) return null;
			return {
				fileName: deck.fileName,
				data: takeAutosaveRecovery({ ...snapshot, data: bytes }, storage),
				timestamp: snapshot.timestamp,
			};
		}
	} catch {
		// Autosave store unavailable: the remembered bytes still stand.
	}
	return current() ? deck : null;
}

async function opensAsPresentation(bytes: Uint8Array): Promise<boolean> {
	const { PptxHandler } = await import('ooxml-core/pptx');
	const check = new PptxHandler();
	try {
		let expected = 0;
		const loaded = await check.load(Uint8Array.from(bytes).buffer, {
			onSlideLoaded({ total }) {
				expected = total;
			},
		});
		return expected > 0 && loaded.slides.length === expected;
	} finally {
		check.dispose();
	}
}
