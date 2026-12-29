import type { CommentReadStateProvider } from 'ooxml-core/embedding';

import { openIdbConnection } from '../storage/idb-connection';
import { COMMENT_READ_DAYS, COMMENT_READ_LIMIT, readStateDay } from './read-state';

const STORE = 'read';
const BY_DAY = 'day';

/** A {@link CommentReadStateProvider} that can also be cleared. */
export type CommentReadStore = CommentReadStateProvider & { clear(): Promise<void> };

/** Keeps what was read until the page closes. */
export function createMemoryCommentReadStore(): CommentReadStore {
	const read = new Set<string>();
	return {
		read: async (keys) => keys.filter((key) => read.has(key)),
		async markRead(keys) {
			for (const key of keys) {
				// Seen again: move it to the end, so the oldest is always first.
				read.delete(key);
				read.add(key);
			}
			for (const key of read) {
				if (read.size <= COMMENT_READ_LIMIT) break;
				read.delete(key);
			}
		},
		async clear() {
			read.clear();
		},
	};
}

function transaction<T>(
	db: IDBDatabase,
	mode: IDBTransactionMode,
	run: (store: IDBObjectStore) => T,
): Promise<T> {
	return new Promise((resolve, reject) => {
		const tx = db.transaction(STORE, mode);
		tx.onabort = () => reject(tx.error ?? new Error('Comment read state could not be stored.'));
		const result = run(tx.objectStore(STORE));
		tx.oncomplete = () => resolve(result);
	});
}

/** Deletes the records of `range`, oldest first, up to `count` of them, then calls `done`. */
function deleteOldest(
	store: IDBObjectStore,
	count: number,
	range?: IDBKeyRange,
	done?: () => void,
): void {
	let left = count;
	const request = store.index(BY_DAY).openCursor(range);
	request.onsuccess = () => {
		const cursor = request.result;
		if (!cursor || left-- <= 0) return done?.();
		cursor.delete();
		cursor.continue();
	};
}

/** Tells the other windows and tabs of this site, and this one's other viewers, what was read. */
function channelOf(name: string): BroadcastChannel | undefined {
	return typeof BroadcastChannel === 'undefined' ? undefined : new BroadcastChannel(`${name}:read`);
}

/**
 * Keeps the comments a person has read on this device, in the IndexedDB database `name`: for each
 * record the key of the comment (`read-state-key.ts`) and the day it was last seen, nothing else.
 * Without IndexedDB it lasts until the page closes. What one window reads, the others of this site
 * hear of at once. `now` is for tests.
 */
export function createCommentReadStore(
	name: string,
	now: () => number = Date.now,
): CommentReadStore {
	const memory = createMemoryCommentReadStore();
	let opening: Promise<IDBDatabase | undefined> | undefined;
	const database = () => {
		const current = (opening ??= openIdbConnection(
			name,
			(db) => db.createObjectStore(STORE).createIndex(BY_DAY, BY_DAY),
			() => {
				if (opening === current) opening = undefined;
			},
		));
		return current;
	};
	const write = (db: IDBDatabase, keys: readonly string[]) =>
		transaction(db, 'readwrite', (store) => {
			const day = readStateDay(now());
			for (const key of keys) store.put({ day }, key);
			deleteOldest(
				store,
				Number.POSITIVE_INFINITY,
				IDBKeyRange.upperBound(day - COMMENT_READ_DAYS),
				// Counted once those are gone, or records still in date would go in their place.
				() => {
					const count = store.count();
					count.onsuccess = () => {
						if (count.result > COMMENT_READ_LIMIT) {
							deleteOldest(store, count.result - COMMENT_READ_LIMIT);
						}
					};
				},
			);
		});
	return {
		async read(keys) {
			const db = await database();
			if (!db) return memory.read(keys);
			const today = readStateDay(now());
			const seen = await transaction(db, 'readonly', (store) => {
				const found: { key: string; day: number }[] = [];
				for (const key of keys) {
					const request = store.get(key);
					request.onsuccess = () => {
						const day = (request.result as { day?: number } | undefined)?.day;
						if (day !== undefined && day > today - COMMENT_READ_DAYS) found.push({ key, day });
					};
				}
				return found;
			});
			// Opening the document again keeps its records, so they expire after the last time.
			const older = seen.filter(({ day }) => day !== today).map(({ key }) => key);
			if (older.length > 0) await write(db, older).catch(() => {});
			return seen.map(({ key }) => key);
		},
		async markRead(keys) {
			if (keys.length === 0) return;
			const db = await database();
			await (db ? write(db, keys) : memory.markRead(keys));
			const channel = channelOf(name);
			channel?.postMessage([...keys]);
			channel?.close();
		},
		subscribe(onRead) {
			const channel = channelOf(name);
			if (channel) {
				channel.onmessage = ({ data }: MessageEvent<unknown>) => {
					if (Array.isArray(data)) onRead(data.filter((key) => typeof key === 'string'));
				};
			}
			return () => channel?.close();
		},
		async clear() {
			await memory.clear();
			const db = await database();
			if (db) await transaction(db, 'readwrite', (store) => store.clear());
		},
	};
}
