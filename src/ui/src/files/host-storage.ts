import type { DocumentStorage } from 'ooxml-core/embedding';

/**
 * Whether the storage a host set is that of the open file. A host sets the storage of the next file
 * and loads that file; when it does not open, the file of before stays, and nothing of it may be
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
		return !this.#isDoubtful || storage === this.#own;
	}
}
