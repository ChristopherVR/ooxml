import {
	cloudFileKind,
	type DocumentRecoveryEntry,
	type DocumentRecoveryStore,
} from 'ooxml-core/embedding';
import { sameRecoveryVersion } from '../files/recovery-store';
import {
	DOCUMENTS,
	INFO_STORE,
	RECOVERY_STORE,
	infoRecord,
	openDocumentDatabase,
	type SuiteCloudRecord,
	type SuiteDocumentInfo,
} from './document-store-db';

export type SuiteFileKind = 'docx' | 'xlsx' | 'pptx' | 'vsdx';
type LibraryRecovery = DocumentRecoveryEntry & { revision?: number };
/** Host-serialized safe identity/revision fields for a connected provider. */
export interface SuiteCloudFile {
	[key: string]: unknown;
	name: string;
	kind: SuiteFileKind;
	access: 'read' | 'write' | 'unknown';
	driveId?: string;
	itemId?: string;
	parentId?: string;
	eTag?: string;
}
/** Stable identifiers only. Capability links and authentication tokens must never be persisted. */
export interface SuiteCloudSource {
	/** Missing on legacy records, which belong to OneDrive. Use a stable provider/account namespace. */
	providerId?: string;
	providerLabel?: string;
	file: SuiteCloudFile;
	baseline: Uint8Array;
	pending: boolean;
}
export interface SuiteDocument {
	id: string;
	name: string;
	kind: SuiteFileKind;
	bytes: Uint8Array;
	revision: number;
	modified: number;
	parent?: { id: string; path: string; revision: number };
	sourceUrl?: string;
	cloud?: SuiteCloudSource;
}

export function suiteFileKind(name: string): SuiteFileKind {
	const kind = cloudFileKind(name);
	if (kind) return kind;
	throw new Error('Choose a Word, Excel, PowerPoint or Visio document.');
}

/** Derive synchronization state for every writer, including assistant edits and version restores. */
function cloudSource(source: SuiteCloudSource, bytes: Uint8Array): SuiteCloudSource {
	const { driveId, itemId, parentId, name, eTag, kind, access } = source.file;
	const pending =
		bytes.length !== source.baseline.length ||
		bytes.some((value, i) => value !== source.baseline[i]);
	if (pending && access !== 'write') throw new Error('This connected document is read-only.');
	const file: SuiteCloudFile =
		source.providerId && source.providerId !== 'onedrive'
			? structuredClone(source.file)
			: {
					name,
					kind,
					access,
					...(driveId ? { driveId } : {}),
					...(itemId ? { itemId } : {}),
					...(eTag ? { eTag } : {}),
					...(parentId ? { parentId } : {}),
				};
	// A custom provider must serialize safe metadata; also strip known credential/link fields here.
	for (const key of ['webUrl', 'accessToken', 'refreshToken', 'downloadUrl']) delete file[key];
	return {
		...(source.providerId ? { providerId: source.providerId } : {}),
		...(source.providerLabel ? { providerLabel: source.providerLabel } : {}),
		file,
		// IndexedDB structured-clones the record when it is put, so no defensive copy is needed here.
		baseline: source.baseline,
		pending,
	};
}

export type { SuiteCloudRecord, SuiteDocumentInfo } from './document-store-db';

/** Browser persistence with transactional revision checks, shared by tabs and Teams attachments. */
export class SuiteDocumentStore {
	private readonly db: Promise<IDBDatabase>;
	constructor(name = 'ooxml-suite-documents') {
		this.db = openDocumentDatabase(name);
	}
	/**
	 * Every document with its bytes. Prefer `listInfo()`, which reads no bytes, and `get(id)` for
	 * the one document that is opened.
	 */
	async list(): Promise<SuiteDocument[]> {
		const db = await this.db;
		return new Promise((resolve, reject) => {
			const request = db.transaction(DOCUMENTS).objectStore(DOCUMENTS).getAll();
			request.onsuccess = () => resolve(request.result as SuiteDocument[]);
			request.onerror = () => reject(request.error);
		});
	}
	/** The library without reading any document bytes (see `SuiteDocumentInfo`). */
	async listInfo(): Promise<SuiteDocumentInfo[]> {
		const db = await this.db;
		return new Promise((resolve, reject) => {
			const request = db.transaction(INFO_STORE).objectStore(INFO_STORE).getAll();
			request.onsuccess = () => resolve(request.result as SuiteDocumentInfo[]);
			request.onerror = () => reject(request.error);
		});
	}
	/** Connected documents without reading any document bytes (see `SuiteCloudRecord`). */
	async listCloud(): Promise<SuiteCloudRecord[]> {
		return (await this.listInfo()).flatMap(({ id, name, kind, revision, cloud }) =>
			cloud ? [{ id, name, kind, revision, cloud }] : [],
		);
	}
	async get(id: string): Promise<SuiteDocument> {
		const db = await this.db;
		return new Promise((resolve, reject) => {
			const request = db.transaction(DOCUMENTS).objectStore(DOCUMENTS).get(id);
			request.onsuccess = () =>
				request.result
					? resolve(request.result as SuiteDocument)
					: reject(new Error('Document not found'));
			request.onerror = () => reject(request.error);
		});
	}
	/** Bind recovery to a library file and its current saved revision, independent of its name. */
	recovery(id: string, revision: () => number): DocumentRecoveryStore {
		const use = async <T>(
			mode: IDBTransactionMode,
			work: (store: IDBObjectStore, source: number) => IDBRequest<T>,
		): Promise<T | undefined> => {
			const expected = revision();
			const db = await this.db;
			return new Promise((resolve, reject) => {
				const tx = db.transaction([INFO_STORE, RECOVERY_STORE], mode);
				const info = tx.objectStore(INFO_STORE).get(id);
				let result: IDBRequest<T> | undefined;
				info.onsuccess = () => {
					const file: SuiteDocumentInfo | undefined = info.result;
					if (file?.revision === expected && expected === revision())
						result = work(tx.objectStore(RECOVERY_STORE), expected);
				};
				tx.oncomplete = () => resolve(result?.result);
				tx.onabort = () => reject(tx.error);
			});
		};
		return {
			readRecovery: async (name) => {
				const source = revision();
				const entry = await use<LibraryRecovery>('readonly', (store) => store.get(id));
				if (!entry || source !== revision()) return undefined;
				return {
					id: name,
					bytes: entry.bytes,
					savedAt: entry.savedAt,
					...(entry.requiresCopy || entry.revision !== source ? { requiresCopy: true } : {}),
				};
			},
			writeRecovery: async (entry) =>
				void (await use('readwrite', (store, source) =>
					store.put({ ...entry, id, revision: source }),
				)),
			clearRecovery: async () => void (await use('readwrite', (store) => store.delete(id))),
			replaceRecovery: async (_name, expected, next) => {
				let replaced = false;
				await use<DocumentRecoveryEntry>('readwrite', (store, source) => {
					const request = store.get(id);
					request.onsuccess = () => {
						const current = request.result as DocumentRecoveryEntry | undefined;
						if (!sameRecoveryVersion(current, expected)) return;
						if (next) store.put({ ...next, id, revision: source });
						else store.delete(id);
						replaced = true;
					};
					return request;
				});
				return replaced;
			},
		};
	}
	async create(
		name: string,
		bytes: Uint8Array,
		extra: Pick<SuiteDocument, 'parent' | 'sourceUrl' | 'cloud'> = {},
	): Promise<SuiteDocument> {
		const doc: SuiteDocument = {
			id: crypto.randomUUID(),
			name,
			kind: suiteFileKind(name),
			bytes,
			revision: 1,
			modified: Date.now(),
			...extra,
		};
		await this.commit([{ document: doc, expected: 0 }]);
		return doc;
	}
	/** Remove one library copy and cached embedded children atomically. Returns snapshots for Undo. */
	async remove(id: string, expected: number): Promise<SuiteDocument[]> {
		const db = await this.db;
		return new Promise((resolve, reject) => {
			const tx = db.transaction([DOCUMENTS, INFO_STORE, RECOVERY_STORE], 'readwrite');
			const records = tx.objectStore(DOCUMENTS);
			const index = tx.objectStore(INFO_STORE);
			const removed: SuiteDocument[] = [];
			let failure: Error | undefined;
			tx.oncomplete = () => resolve(removed);
			tx.onabort = () => reject(failure ?? tx.error ?? new Error('Removal failed'));
			// The family is found in the bytes-free index; only the removed documents are read.
			const request = index.getAll();
			request.onsuccess = () => {
				const all = request.result as SuiteDocumentInfo[];
				if (all.find((d) => d.id === id)?.revision !== expected) {
					failure = new Error('This file changed in another session. Refresh before removing it.');
					tx.abort();
					return;
				}
				const ids = new Set([id]);
				let count = 0;
				while (count !== ids.size) {
					count = ids.size;
					for (const doc of all) if (doc.parent && ids.has(doc.parent.id)) ids.add(doc.id);
				}
				for (const doc of all) {
					if (!ids.has(doc.id)) continue;
					const read = records.get(doc.id);
					read.onsuccess = () => {
						if (read.result) removed.push(read.result as SuiteDocument);
						records.delete(doc.id);
						index.delete(doc.id);
						tx.objectStore(RECOVERY_STORE).delete(doc.id);
					};
				}
			};
		});
	}

	/** All replacements succeed together, including child and parent when saving an embedding. */
	async commit(changes: { document: SuiteDocument; expected: number }[]): Promise<void> {
		changes = changes.map(({ document, expected }) => ({
			document: document.cloud
				? { ...document, cloud: cloudSource(document.cloud, document.bytes) }
				: document,
			expected,
		}));
		const db = await this.db;
		return new Promise((resolve, reject) => {
			// The editor clears the exact snapshot it saved after commit. Other tabs'
			// versions and copies kept for later must remain available to recover.
			const tx = db.transaction([DOCUMENTS, INFO_STORE], 'readwrite');
			const records = tx.objectStore(DOCUMENTS);
			const index = tx.objectStore(INFO_STORE);
			let failure: Error | undefined;
			tx.oncomplete = () => resolve();
			tx.onabort = () => reject(failure ?? tx.error ?? new Error('Save failed'));
			for (const { document, expected } of changes) {
				const request = records.get(document.id);
				request.onsuccess = () => {
					if (((request.result as SuiteDocument | undefined)?.revision ?? 0) !== expected) {
						failure = new Error(
							`${document.name} changed in another session. Reopen it before saving.`,
						);
						tx.abort();
						return;
					}
					records.put(document);
					index.put(infoRecord(document));
				};
			}
		});
	}
}
