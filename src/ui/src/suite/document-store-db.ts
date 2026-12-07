import type { SuiteCloudSource, SuiteDocument, SuiteFileKind } from './document-store';

/** A connected document without its bytes: what a lookup by cloud identity needs. */
export interface SuiteCloudRecord {
	id: string;
	name: string;
	kind: SuiteFileKind;
	revision: number;
	cloud: Omit<SuiteCloudSource, 'baseline'>;
}

/**
 * A library entry without any bytes: what the file list, search, the embedded-document lookup and
 * the assistant's file picker need. `size` is the length of the document's bytes.
 */
export interface SuiteDocumentInfo {
	id: string;
	name: string;
	kind: SuiteFileKind;
	revision: number;
	modified: number;
	size: number;
	parent?: { id: string; path: string; revision: number };
	sourceUrl?: string;
	cloud?: Omit<SuiteCloudSource, 'baseline'>;
}

export const DOCUMENTS = 'documents';
export const INFO_STORE = 'info';
export const RECOVERY_STORE = 'recovery';
/**
 * 1: documents; 2: adds `cloud`, an index of the connected documents; 3: replaces it with `info`,
 * the bytes-free library index, which also holds each connected document's provider identity.
 * 4: adds `recovery` for unsaved AutoRecover copies.
 */
const VERSION = 4;

export function infoRecord(doc: SuiteDocument): SuiteDocumentInfo {
	const { bytes, cloud, ...rest } = doc;
	const info: SuiteDocumentInfo = { ...rest, size: bytes.length };
	if (cloud) {
		const { baseline: _baseline, ...source } = cloud;
		info.cloud = source;
	}
	return info;
}

/**
 * Opens (and upgrades) the library database. An upgrade from an earlier version keeps every
 * document and fills the index from them in the same upgrade transaction, so a library is never
 * seen half migrated: the upgrade reads each document's bytes once, later loads never do.
 */
export function openDocumentDatabase(name: string): Promise<IDBDatabase> {
	return new Promise((resolve, reject) => {
		const request = indexedDB.open(name, VERSION);
		request.onupgradeneeded = (event) => {
			const db = request.result;
			const has = (store: string) => db.objectStoreNames.contains(store);
			if (!has(DOCUMENTS)) db.createObjectStore(DOCUMENTS, { keyPath: 'id' });
			if (!has(RECOVERY_STORE)) db.createObjectStore(RECOVERY_STORE, { keyPath: 'id' });
			if (has('cloud')) db.deleteObjectStore('cloud');
			if (has(INFO_STORE)) return;
			const info = db.createObjectStore(INFO_STORE, { keyPath: 'id' });
			if (event.oldVersion < 1) return;
			const cursor = request.transaction!.objectStore(DOCUMENTS).openCursor();
			cursor.onsuccess = () => {
				const entry = cursor.result;
				if (!entry) return;
				info.put(infoRecord(entry.value as SuiteDocument));
				entry.continue();
			};
		};
		request.onsuccess = () => resolve(request.result);
		request.onerror = () => reject(request.error);
	});
}
