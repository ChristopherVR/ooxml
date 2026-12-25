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
 *
 * - `loading(editor)`: a load begins; the host may set its storage later in the same task. Without
 *   an editor the load has failed, and the file of before stays.
 * - `opened`: another file is open. A storage set since its load began is that of the file after it.
 * - `stored`: the open file is in this storage now.
 * - `set`: hosts may also set the first storage after the load. It is doubtful when it may be meant
 *   for a file that is loading, or that did not open.
 *
 * (Told here because a comment on a member stays in the bundle that every editor loads.)
 */
export class HostStorage {
	#own: DocumentStorage | undefined;
	#next: DocumentStorage | undefined;
	#isDoubtful = false;

	loading(editor?: { storage?: DocumentStorage | undefined }): void {
		this.#isDoubtful = !this.#own;
		this.#next = undefined;
		queueMicrotask(() => (this.#next = editor?.storage));
	}

	opened(storage: DocumentStorage | undefined): void {
		this.stored(this.#next ?? storage);
		this.#next = undefined;
	}

	stored(storage: DocumentStorage | undefined): void {
		this.#own = storage;
		this.#isDoubtful = false;
	}

	set(storage: DocumentStorage | undefined): void {
		if (this.#own || !storage) return;
		// A load of the next file begins in the same task.
		queueMicrotask(() => {
			if (!this.#isDoubtful) this.#own ??= storage;
		});
	}

	has(storage: DocumentStorage | undefined): boolean {
		return this.#own ? isSameStorage(storage, this.#own) : !this.#isDoubtful;
	}
}
