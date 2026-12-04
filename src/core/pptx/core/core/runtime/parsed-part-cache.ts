/**
 * What the load read from definition parts that a deck repeats byte for byte, kept for one load.
 *
 * PowerPoint writes a SmartArt layout, colours and quick-style part per diagram, but most diagrams
 * of a deck use the same few definitions. Parsing and theme-resolving each copy was a third of
 * the load of a deck with many diagrams. A result is built once per part text and per scope (the
 * part kind and, for the parts whose colours and fonts come from the theme, the theme state that
 * resolved them).
 *
 * Each element still gets its own copy: the loaded model is editable in place (a caller may set
 * `layoutDefinition.uniqueId` and save), so elements must not share mutable structure. Copying the
 * plain result is a small fraction of parsing and resolving it again.
 */
export class ParsedPartCache {
	private readonly scopes = new Map<string, Map<string, unknown>>();
	private readonly ids = new WeakMap<object, number>();
	private nextId = 1;

	/** A number naming `value`'s identity for a scope key (0 for none). */
	identity(value: object | undefined | null): number {
		if (!value) return 0;
		let id = this.ids.get(value);
		if (id === undefined) {
			id = this.nextId++;
			this.ids.set(value, id);
		}
		return id;
	}

	/** A copy of the result for `text` in `scope`, built by `build` the first time. */
	resolve<T>(scope: string, text: string, build: () => T): T {
		let byText = this.scopes.get(scope);
		if (!byText) {
			byText = new Map();
			this.scopes.set(scope, byText);
		}
		let value: unknown;
		if (byText.has(text)) value = byText.get(text);
		else {
			value = build();
			byText.set(text, value);
		}
		return copyPlainData(value) as T;
	}

	clear(): void {
		this.scopes.clear();
	}
}

/**
 * A deep copy of plain data: arrays and plain objects are rebuilt, anything else (primitives,
 * binary views, class instances) is carried over as is. Repeated references stay repeated.
 */
export function copyPlainData<T>(value: T, seen = new Map<object, unknown>()): T {
	if (value === null || typeof value !== 'object') return value;
	const known = seen.get(value);
	if (known !== undefined) return known as T;
	if (Array.isArray(value)) {
		const copy: unknown[] = new Array(value.length);
		seen.set(value, copy);
		for (let index = 0; index < value.length; index++)
			copy[index] = copyPlainData(value[index], seen);
		return copy as T;
	}
	const prototype: unknown = Object.getPrototypeOf(value);
	if (prototype !== Object.prototype && prototype !== null) return value;
	const copy: Record<string, unknown> = {};
	seen.set(value, copy);
	for (const key of Object.keys(value))
		copy[key] = copyPlainData((value as Record<string, unknown>)[key], seen);
	return copy as T;
}
