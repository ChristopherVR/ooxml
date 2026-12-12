/**
 * IndexedDB-backed autosave recovery store, shared by every binding.
 *
 * Extracted from the React `useAutosave` hook so Vue/Angular reuse the same
 * database (`pptx-viewer-autosave` / `recoveryVersions`) instead of each
 * binding growing its own copy. Records are keyed by the host-supplied file
 * path; on quota exhaustion the oldest expired record is evicted and the write is
 * retried once.
 */

import type { DocumentStorage } from 'ooxml-core/embedding';
import { getAcknowledgedAutosaveRecoveryTimestamp } from './autosave-recovery-acknowledgement';
import { getSessionTabId } from './session-tab';
import { replaceRecovery, storageRecoveryStore } from '../../files/recovery-store';

import {
	hostRecoveryStore,
	listHostSnapshots,
	readHostSnapshot,
	type AutosaveRecord,
} from './autosave-host-store';

export type { AutosaveRecord } from './autosave-host-store';

export const AUTOSAVE_DB_NAME = 'pptx-viewer-autosave';
export const AUTOSAVE_DB_VERSION = 1;
export const AUTOSAVE_STORE_NAME = 'recoveryVersions';
export const RECOVERY_FRESH_MS = 24 * 60 * 60 * 1000;

/** Default autosave interval in seconds. */
export const AUTOSAVE_DEFAULT_INTERVAL_SECONDS = 120;

/** Minimum allowed autosave interval in seconds. */
export const AUTOSAVE_MIN_INTERVAL_SECONDS = 10;

/** Clamp a user-supplied interval (seconds) and convert to milliseconds. */
export function autosaveIntervalMs(intervalSeconds: number): number {
	return Math.max(intervalSeconds, AUTOSAVE_MIN_INTERVAL_SECONDS) * 1000;
}

export function openAutosaveDb(): Promise<IDBDatabase> {
	return new Promise((resolve, reject) => {
		const req = indexedDB.open(AUTOSAVE_DB_NAME, AUTOSAVE_DB_VERSION);
		req.onupgradeneeded = () => {
			const db = req.result;
			if (!db.objectStoreNames.contains(AUTOSAVE_STORE_NAME)) {
				db.createObjectStore(AUTOSAVE_STORE_NAME, { keyPath: 'key' });
			}
		};
		req.onsuccess = () => resolve(req.result);
		req.onerror = () => reject(req.error);
	});
}

/** Delete the oldest entry in the autosave store. Returns true if one was removed. */
export async function deleteOldestAutosaveEntry(before = Infinity): Promise<boolean> {
	const db = await openAutosaveDb();
	return new Promise((resolve) => {
		try {
			const tx = db.transaction(AUTOSAVE_STORE_NAME, 'readwrite');
			const store = tx.objectStore(AUTOSAVE_STORE_NAME);
			let oldestKey: IDBValidKey | null = null;
			let oldestTimestamp = before;
			const cursorReq = store.openCursor();
			cursorReq.onsuccess = () => {
				const cursor = cursorReq.result;
				if (cursor) {
					const value = cursor.value as { timestamp?: number };
					if (typeof value.timestamp === 'number' && value.timestamp < oldestTimestamp) {
						oldestTimestamp = value.timestamp;
						oldestKey = cursor.primaryKey;
					}
					cursor.continue();
				} else if (oldestKey !== null) {
					store.delete(oldestKey);
				}
			};
			tx.oncomplete = () => {
				db.close();
				resolve(oldestKey !== null);
			};
			tx.onerror = () => {
				db.close();
				resolve(false);
			};
			tx.onabort = tx.onerror;
		} catch {
			try {
				db.close();
			} catch {
				// Ignore
			}
			resolve(false);
		}
	});
}

/**
 * The timestamp of the last snapshot THIS page wrote for each key. The store is shared by every
 * tab, so a snapshot is "someone else's" unless it is in here; a page does not need the copy of
 * its own work back (see {@link wasWrittenByThisPage}).
 */
const ownWrites = new Map<string, number>();
const hostWrites = new WeakMap<object, Map<string, number>>();
function writes(storage?: DocumentStorage | null) {
	const host = hostRecoveryStore(storage);
	if (!host) return ownWrites;
	let map = hostWrites.get(host);
	if (!map) hostWrites.set(host, (map = new Map<string, number>()));
	return map;
}

/** True when this page itself wrote the snapshot for `key` stamped `timestamp`. */
export function wasWrittenByThisPage(
	key: string,
	timestamp: number,
	storage?: DocumentStorage | null,
): boolean {
	return writes(storage).get(key) === timestamp;
}

type ExpectedVersion =
	| 'owned'
	| (Pick<AutosaveRecord, 'timestamp'> & Partial<Pick<AutosaveRecord, 'data' | 'size'>>);

// Older browser snapshots used ArrayBuffer. Keep the byte comparison and
// the recovery loader consistent when opening one after an upgrade.
function snapshotBytes(data: Uint8Array | ArrayBuffer): Uint8Array {
	return data instanceof Uint8Array ? data : new Uint8Array(data);
}

function matchesVersion(
	key: string,
	record: AutosaveRecord,
	storage: DocumentStorage | null | undefined,
	expected: ExpectedVersion,
): boolean {
	if (expected === 'owned')
		return (
			wasWrittenByThisPage(key, record.timestamp, storage) ||
			getAcknowledgedAutosaveRecoveryTimestamp(key, storage) === record.timestamp
		);
	if (
		expected.timestamp !== record.timestamp ||
		(expected.size !== undefined && expected.size !== record.size)
	)
		return false;
	if (!expected.data) return true;
	const current = snapshotBytes(record.data);
	return (
		expected.data.byteLength === current.byteLength &&
		snapshotBytes(expected.data).every((byte, index) => byte === current[index])
	);
}

function replaceable(key: string, record: AutosaveRecord, storage?: DocumentStorage | null) {
	return (
		Date.now() - record.timestamp >= RECOVERY_FRESH_MS ||
		matchesVersion(key, record, storage, 'owned')
	);
}

function putAutosaveRecord(filePath: string, data: Uint8Array): Promise<boolean> {
	return openAutosaveDb().then(
		(db) =>
			new Promise<boolean>((resolve, reject) => {
				const tx = db.transaction(AUTOSAVE_STORE_NAME, 'readwrite');
				const store = tx.objectStore(AUTOSAVE_STORE_NAME);
				const read = store.get(filePath);
				let timestamp: number | undefined;
				read.onsuccess = () => {
					const existing = read.result as AutosaveRecord | undefined;
					if (existing && !replaceable(filePath, existing)) return;
					timestamp = Math.max(Date.now(), (existing?.timestamp ?? -1) + 1);
					const tabId = getSessionTabId();
					store.put({
						key: filePath,
						data,
						timestamp,
						size: data.byteLength,
						...(tabId && { tabId }),
					});
				};
				tx.oncomplete = () => {
					if (timestamp !== undefined) ownWrites.set(filePath, timestamp);
					db.close();
					resolve(timestamp !== undefined);
				};
				tx.onerror = () => {
					db.close();
					reject(tx.error);
				};
				tx.onabort = tx.onerror;
			}),
	);
}

// ---------------------------------------------------------------------------
// Read helpers (for host-app recovery flows)
//
// Each helper takes the viewer's `storage` last: when it provides the recovery methods of
// `ooxml-core/embedding`, the snapshot lives with the host instead of in IndexedDB.
// ---------------------------------------------------------------------------

/**
 * Retrieve a single autosave snapshot by file path.
 * Returns undefined when no snapshot exists.
 */
export async function getAutosaveSnapshot(
	filePath: string,
	storage?: DocumentStorage | null,
): Promise<AutosaveRecord | undefined> {
	const host = hostRecoveryStore(storage);
	if (host) {
		return readHostSnapshot(host, filePath);
	}
	const db = await openAutosaveDb();
	return new Promise((resolve) => {
		const tx = db.transaction(AUTOSAVE_STORE_NAME, 'readonly');
		const store = tx.objectStore(AUTOSAVE_STORE_NAME);
		const req = store.get(filePath);
		req.onsuccess = () => {
			db.close();
			const record = req.result as AutosaveRecord | undefined;
			resolve(record && { ...record, data: snapshotBytes(record.data) });
		};
		req.onerror = () => {
			db.close();
			resolve(undefined);
		};
	});
}

/**
 * List all autosave snapshots (without the heavy `data` blob).
 * Useful for showing a recovery picker on app start.
 */
export async function listAutosaveSnapshots(
	storage?: DocumentStorage | null,
): Promise<Array<{ key: string; timestamp: number; size: number }>> {
	const host = hostRecoveryStore(storage);
	if (host) {
		return listHostSnapshots(host);
	}
	const db = await openAutosaveDb();
	return new Promise((resolve) => {
		const results: Array<{ key: string; timestamp: number; size: number }> = [];
		try {
			const tx = db.transaction(AUTOSAVE_STORE_NAME, 'readonly');
			const store = tx.objectStore(AUTOSAVE_STORE_NAME);
			const cursorReq = store.openCursor();
			cursorReq.onsuccess = () => {
				const cursor = cursorReq.result;
				if (cursor) {
					const val = cursor.value as AutosaveRecord;
					results.push({ key: val.key, timestamp: val.timestamp, size: val.size });
					cursor.continue();
				}
			};
			tx.oncomplete = () => {
				db.close();
				resolve(results);
			};
			tx.onerror = () => {
				db.close();
				resolve([]);
			};
		} catch {
			try {
				db.close();
			} catch {
				// Ignore
			}
			resolve([]);
		}
	});
}

/** Lifecycle cleanup is limited to the closing deck's own last write. Never
 * sweep unrelated files or delete an offered recovery copy on unmount. */
export function clearClosedAutosaveSnapshot(
	filePath: string | undefined,
	storage?: DocumentStorage | null,
): void {
	if (!filePath) return;
	const timestamp = writes(storage).get(filePath);
	if (timestamp === undefined) return;
	void deleteAutosaveSnapshot(filePath, storage, { timestamp }).catch(() => {
		// The closing viewer cannot report storage failures.
	});
}

/** Delete a snapshot, rejecting when IndexedDB cannot commit the transaction. */
export async function deleteAutosaveSnapshot(
	filePath: string,
	storage?: DocumentStorage | null,
	expected?: ExpectedVersion,
): Promise<boolean> {
	const host = hostRecoveryStore(storage);
	if (host) {
		const current = await readHostSnapshot(host, filePath);
		if (!current) return true;
		if (expected && !matchesVersion(filePath, current, storage, expected)) return false;
		const deleted = await replaceRecovery(storageRecoveryStore(storage)!, filePath, {
			name: filePath,
			savedAt: current.timestamp,
			bytes: current.data,
		});
		if (deleted && writes(storage).get(filePath) === current.timestamp)
			writes(storage).delete(filePath);
		return deleted;
	}
	const db = await openAutosaveDb();
	return new Promise((resolve, reject) => {
		try {
			const tx = db.transaction(AUTOSAVE_STORE_NAME, 'readwrite');
			const store = tx.objectStore(AUTOSAVE_STORE_NAME);
			const read = store.get(filePath);
			let accepted = false;
			read.onsuccess = () => {
				const current = read.result as AutosaveRecord | undefined;
				if (current && expected && !matchesVersion(filePath, current, storage, expected)) return;
				store.delete(filePath);
				accepted = true;
			};
			tx.oncomplete = () => {
				if (accepted) ownWrites.delete(filePath);
				db.close();
				resolve(accepted);
			};
			const rejectDelete = (): void => {
				db.close();
				reject(tx.error ?? new Error(`Failed to delete autosave snapshot: ${filePath}`));
			};
			tx.onerror = rejectDelete;
			tx.onabort = rejectDelete;
		} catch (error) {
			try {
				db.close();
			} catch {
				// Ignore
			}
			reject(error);
		}
	});
}

// ---------------------------------------------------------------------------
// Write helpers
// ---------------------------------------------------------------------------

/**
 * Persist a recovery snapshot. On QuotaExceededError the oldest expired record is
 * dropped and the write retried once. With a host recovery store (`storage`),
 * the host keeps it instead and its own retention applies.
 */
export async function saveAutosaveSnapshot(
	filePath: string,
	data: Uint8Array,
	storage?: DocumentStorage | null,
): Promise<boolean> {
	const host = hostRecoveryStore(storage);
	if (host) {
		const current = await readHostSnapshot(host, filePath);
		if (current && !replaceable(filePath, current, storage)) return false;
		const timestamp = Math.max(Date.now(), (current?.timestamp ?? -1) + 1);
		const saved = await replaceRecovery(
			storageRecoveryStore(storage)!,
			filePath,
			current && { name: filePath, savedAt: current.timestamp, bytes: current.data },
			{ name: filePath, savedAt: timestamp, bytes: data },
		);
		if (saved) writes(storage).set(filePath, timestamp);
		return saved;
	}
	try {
		return await putAutosaveRecord(filePath, data);
	} catch (err) {
		const errName = err instanceof Error || err instanceof DOMException ? err.name : '';
		if (errName !== 'QuotaExceededError') {
			throw err;
		}
		const deleted = await deleteOldestAutosaveEntry(Date.now() - RECOVERY_FRESH_MS);
		if (!deleted) {
			throw err;
		}
		return putAutosaveRecord(filePath, data);
	}
}
