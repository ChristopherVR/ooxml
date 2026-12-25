import { sameRecoveryVersion, type RecoveryEntry, type RecoveryStore } from './recovery-store';

/** The recovery copies of this browser. */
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
				return {
					name,
					bytes: entry.bytes,
					savedAt: entry.savedAt,
					...('requiresCopy' in entry && entry.requiresCopy === true ? { requiresCopy: true } : {}),
					...('base' in entry && entry.base instanceof Uint8Array ? { base: entry.base } : {}),
				};
			return undefined;
		},
		put: async (entry) => void (await run('readwrite', (store) => store.put(entry))),
		delete: async (name) => void (await run('readwrite', (store) => store.delete(name))),
		replace: async (name, expected, next) => {
			const transaction = (await database()).transaction(storeName, 'readwrite');
			const store = transaction.objectStore(storeName);
			const request = store.get(name);
			return new Promise<boolean>((resolve, reject) => {
				let accepted = false;
				request.onsuccess = () => {
					const current = request.result as RecoveryEntry | undefined;
					if (current && !(current.bytes instanceof Uint8Array)) return;
					if (!sameRecoveryVersion(current, expected)) return;
					if (next) store.put(next);
					else store.delete(name);
					accepted = true;
				};
				transaction.oncomplete = () => resolve(accepted);
				transaction.onabort = () => reject(transaction.error);
			});
		},
	};
}
