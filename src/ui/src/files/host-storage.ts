import type { DocumentStorage } from 'ooxml-core/embedding';

/** The same `live` in a new object, as a host's render makes one, is the same file. */
export const isSameStorage = (
	a: DocumentStorage | undefined,
	b: DocumentStorage | undefined,
): boolean => a === b || (!!a?.live && a.live === b?.live);

/**
 * Whether the storage a host set is that of the open file. A host sets the storage of the next file,
 * maybe long before that file is there, and it may not open at all: nothing of the open file may be
 * stored by itself in the place of the other one.
 */
export class HostStorage {
	#own: DocumentStorage | undefined;
	#isDoubtful = false;

	/** A file opened, or the user saved the open one: its storage is `storage`. */
	opened(storage: DocumentStorage | undefined): void {
		this.#own = storage;
		this.#isDoubtful = false;
	}

	/** Hosts may also set the storage after the load. `isLoading`: whether another file is on its way. */
	set(storage: DocumentStorage | undefined, isLoading: () => boolean): void {
		if (this.#own || !storage || this.#isDoubtful) return;
		// A load of the next file begins in the same task.
		queueMicrotask(() => {
			if (!isLoading() && !this.#isDoubtful) this.#own ??= storage;
		});
	}

	/** Another file did not open. */
	kept(): void {
		this.#isDoubtful = true;
	}

	has(storage: DocumentStorage | undefined): boolean {
		return this.#own ? isSameStorage(storage, this.#own) : !this.#isDoubtful;
	}
}
