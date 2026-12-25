import { recoveryStoreOf, type DocumentStorage } from 'ooxml-core/embedding';

export interface RecoveryEntry {
	name: string;
	savedAt: number;
	bytes: Uint8Array;
	requiresCopy?: boolean;
	/** The file that the edits were made to, to combine them with a newer one. */
	base?: Uint8Array;
}

export interface RecoveryStore {
	get(name: string): Promise<RecoveryEntry | undefined>;
	put(entry: RecoveryEntry): Promise<void>;
	delete(name: string): Promise<void>;
	/** Compare and write in a single transaction where the backing store supports it. */
	replace?(name: string, expected?: RecoveryEntry, next?: RecoveryEntry): Promise<boolean>;
}

type RecoveryVersion = Pick<RecoveryEntry, 'bytes' | 'savedAt'>;

export function sameRecoveryVersion(
	current: RecoveryVersion | undefined,
	expected: RecoveryVersion | undefined,
): boolean {
	if (!current || !expected) return current === expected;
	return (
		current.savedAt === expected.savedAt &&
		current.bytes.byteLength === expected.bytes.byteLength &&
		current.bytes.every((value, index) => expected.bytes[index] === value)
	);
}

/** A filename alone cannot identify a recovery copy. Only overwrite or clear the version
 * this editor wrote or restored. Keep for later leaves an unrelated version untouched. */
export class RecoverySlot {
	#owned: RecoveryEntry | undefined;

	accept(entry: RecoveryEntry): void {
		this.#owned = entry;
	}

	async replace(store: RecoveryStore, name: string, next?: RecoveryEntry): Promise<boolean> {
		const expected = this.#owned;
		if ((!next && !expected) || (expected && name !== expected.name)) return false;
		if (next && expected?.requiresCopy) next = { ...next, requiresCopy: true };
		if (!(await replaceRecovery(store, name, expected, next))) return false;
		this.#owned = next;
		return true;
	}
}

export async function replaceRecovery(
	store: RecoveryStore,
	name: string,
	expected?: RecoveryEntry,
	next?: RecoveryEntry,
): Promise<boolean> {
	if (store.replace) return store.replace(name, expected, next);
	if (!sameRecoveryVersion(await store.get(name), expected)) return false;
	if (next) await store.put(next);
	else await store.delete(name);
	return true;
}

export function storageRecoveryStore(
	storage: DocumentStorage | null | undefined,
): RecoveryStore | undefined {
	const recovery = recoveryStoreOf(storage);
	if (!recovery) return undefined;
	const toHost = (entry: RecoveryEntry) => ({
		id: entry.name,
		savedAt: entry.savedAt,
		bytes: entry.bytes,
		...(entry.requiresCopy ? { requiresCopy: true } : {}),
	});
	return {
		get: async (name) => {
			const entry = await recovery.readRecovery(name);
			return (
				entry && {
					name,
					savedAt: entry.savedAt,
					bytes: entry.bytes,
					...(entry.requiresCopy ? { requiresCopy: true } : {}),
				}
			);
		},
		put: (entry) => recovery.writeRecovery(toHost(entry)),
		delete: (name) => recovery.clearRecovery(name),
		...(recovery.replaceRecovery
			? {
					replace: (name: string, expected?: RecoveryEntry, next?: RecoveryEntry) =>
						recovery.replaceRecovery!(name, expected && toHost(expected), next && toHost(next)),
				}
			: {}),
	};
}
