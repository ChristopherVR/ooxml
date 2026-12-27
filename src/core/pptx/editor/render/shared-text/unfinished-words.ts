/**
 * unfinished-words.ts: words whose author never said that they are written.
 *
 * A word that has to go stays until its author is done with it (typed-version.ts). Somebody whose
 * page crashed or lost the line never is, and both versions would stay for everybody.
 */
import type { YText } from './text-units';
import type { WordNote } from './word-notes';

/** Far longer than a page waits before it says that a word of its own is written. */
const PATIENCE = 10_000;

export class UnfinishedWords {
	readonly #onOver: (textId: string, text: YText) => void;
	readonly #timers = new Map<string, ReturnType<typeof setTimeout>>();
	/** The texts whose words all count as written, while they are looked at. */
	readonly #over = new Set<string>();

	constructor(onOver: (textId: string, text: YText) => void) {
		this.#onOver = onOver;
	}

	/** The notes to decide by. */
	read(textId: string, notes: readonly WordNote[]): readonly WordNote[] {
		return this.#over.has(textId)
			? notes.map((note) => (note.kind === 'changing' ? { ...note, kind: 'changed' } : note))
			: notes;
	}

	/** `text` has one, or none if it is not given. A new note there starts the time again. */
	watch(textId: string, text: YText | undefined): void {
		clearTimeout(this.#timers.get(textId));
		this.#timers.delete(textId);
		if (!text) {
			return;
		}
		const timer = setTimeout(() => {
			this.#timers.delete(textId);
			if (!text._item?.deleted) {
				this.#over.add(textId);
				this.#onOver(textId, text);
				this.#over.delete(textId);
			}
		}, PATIENCE);
		(timer as { unref?: () => void }).unref?.();
		this.#timers.set(textId, timer);
	}

	dispose(): void {
		this.#timers.forEach((timer) => clearTimeout(timer));
		this.#timers.clear();
	}
}
