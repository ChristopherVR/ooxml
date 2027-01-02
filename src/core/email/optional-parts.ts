/**
 * Parts of the printer that only some bodies need. One that cannot be loaded does not stop the
 * export: what it is for is printed plainly, and `notes` says so. Each is asked for once.
 */
export class OptionalParts {
	readonly #parts = new Map<string, Promise<unknown>>();
	constructor(readonly notes: Set<string>) {}

	/** The part, or `undefined` when it cannot be loaded; `what` names it. */
	load<T>(what: string, load: () => Promise<T>): Promise<T | undefined> {
		let part = this.#parts.get(what) as Promise<T | undefined> | undefined;
		if (!part) {
			part = load().catch(() => {
				this.notes.add(`${what} could not be loaded; what it is for is printed plainly.`);
				return undefined;
			});
			this.#parts.set(what, part);
		}
		return part;
	}
}
