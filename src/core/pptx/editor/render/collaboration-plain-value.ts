/**
 * collaboration-plain-value.ts: which values of the shared document may enter a model.
 *
 * A document can hold more than JSON: a shared type of its own under any key, bytes, another
 * document. A model holds none of these (rich text is the one shared type that is read, by its own
 * reader), and code that follows one would read far more than the value.
 */

/** Deeper than any structure of the model, and shallow enough for every engine's call stack. */
export const MAX_VALUE_DEPTH = 200;

/** Whether `value` is an object literal, of this page or of another realm. */
export function isPlainRecord(value: object): value is Record<string, unknown> {
	const proto: unknown = Object.getPrototypeOf(value);
	return proto === null || Object.getPrototypeOf(proto) === null;
}

function isPlainObject(value: object, depth: number, seen: Map<object, boolean>): boolean {
	const known = seen.get(value);
	if (known !== undefined) return known;
	if (depth > MAX_VALUE_DEPTH) return false;
	// Until all of it was read, so that a value inside itself is not one.
	seen.set(value, false);
	if (!Array.isArray(value) && !isPlainRecord(value)) return false;
	for (const item of Object.values(value)) {
		if (!isPlain(item, depth + 1, seen)) return false;
	}
	seen.set(value, true);
	return true;
}

function isPlain(value: unknown, depth: number, seen: Map<object, boolean>): boolean {
	if (typeof value === 'object') {
		return value === null || isPlainObject(value, depth, seen);
	}
	return typeof value !== 'function' && typeof value !== 'symbol' && typeof value !== 'bigint';
}

/** Whether `value` is made of nothing but what JSON can say. Each object is read once. */
export function isPlainValue(value: unknown): boolean {
	return typeof value === 'string' || typeof value === 'number' || isPlain(value, 0, new Map());
}
