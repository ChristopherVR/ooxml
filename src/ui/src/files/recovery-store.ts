import { recoveryStoreOf, type DocumentStorage } from 'ooxml-core/embedding';

export interface RecoveryEntry {
	name: string;
	savedAt: number;
	bytes: Uint8Array;
}

export interface RecoveryStore {
	get(name: string): Promise<RecoveryEntry | undefined>;
	put(entry: RecoveryEntry): Promise<void>;
	delete(name: string): Promise<void>;
}

export function indexedDbRecoveryStore(
	databaseName: string,
	storeName: string,
	factory?: IDBFactory,
): RecoveryStore | undefined {
	let idb: IDBFactory | undefined;
	try {
		idb = factory ?? globalThis.indexedDB;
	} catch {
		return undefined;
	}
	if (!idb) return undefined;
	const storage = idb;
	let opened: Promise<IDBDatabase> | undefined;
	const database = (): Promise<IDBDatabase> => {
		opened ??= new Promise((resolve, reject) => {
			const request = storage.open(databaseName, 1);
			request.onupgradeneeded = () =>
				request.result.createObjectStore(storeName, { keyPath: 'name' });
			request.onsuccess = () => resolve(request.result);
			request.onerror = () => reject(request.error);
		});
		return opened;
	};
	const run = async <T>(
		mode: IDBTransactionMode,
		work: (store: IDBObjectStore) => IDBRequest<T>,
	) => {
		const transaction = (await database()).transaction(storeName, mode);
		const request = work(transaction.objectStore(storeName));
		return new Promise<T>((resolve, reject) => {
			transaction.oncomplete = () => resolve(request.result);
			transaction.onabort = () => reject(transaction.error);
		});
	};
	return {
		get: async (name) => {
			const entry: unknown = await run('readonly', (store) => store.get(name));
			if (
				entry &&
				typeof entry === 'object' &&
				'bytes' in entry &&
				entry.bytes instanceof Uint8Array &&
				'savedAt' in entry &&
				typeof entry.savedAt === 'number' &&
				Number.isFinite(entry.savedAt)
			)
				return { name, bytes: entry.bytes, savedAt: entry.savedAt };
			return undefined;
		},
		put: async (entry) => void (await run('readwrite', (store) => store.put(entry))),
		delete: async (name) => void (await run('readwrite', (store) => store.delete(name))),
	};
}

export function storageRecoveryStore(
	storage: DocumentStorage | null | undefined,
): RecoveryStore | undefined {
	const recovery = recoveryStoreOf(storage);
	if (!recovery) return undefined;
	return {
		get: async (name) => {
			const entry = await recovery.readRecovery(name);
			return entry && { name, savedAt: entry.savedAt, bytes: entry.bytes };
		},
		put: (entry) =>
			recovery.writeRecovery({ id: entry.name, savedAt: entry.savedAt, bytes: entry.bytes }),
		delete: (name) => recovery.clearRecovery(name),
	};
}
