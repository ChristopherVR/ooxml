/**
 * Names a session never gives twice, not even after an undo: an object a script still holds of a
 * deleted slide or shape must not come to stand for a later one.
 */
export class SessionIds {
	#slides = 0;
	/** By slide key or part: the first shape id nothing has had there. */
	readonly #shapes = new Map<string, number>();
	readonly #repaired = new Map<string, number>();

	nextSlideKey(): string {
		return `slide-${++this.#slides}`;
	}

	/** Notes that the owner's ids below `next` are in use. */
	reserveShapeIds(owner: string, next: number): void {
		this.#shapes.set(owner, Math.max(this.#shapes.get(owner) ?? 0, next));
	}

	/** A shape id that is new to the owner, `lowest` at least. */
	takeShapeId(owner: string, lowest: number): number {
		this.reserveShapeIds(owner, lowest);
		const id = this.#shapes.get(owner) ?? lowest;
		this.#shapes.set(owner, id + 1);
		return id;
	}

	/**
	 * Where the ids given to shapes without a usable one start. The same for every batch, since one
	 * that only reads gives them without saving them.
	 */
	firstRepairedId(owner: string, lowest: number): number {
		const first = this.#repaired.get(owner) ?? lowest;
		this.#repaired.set(owner, first);
		return first;
	}
}
