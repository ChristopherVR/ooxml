// The transport of a shared document can carry values that JSON cannot, such as a BigInt. No editor
// writes one, but `JSON.stringify` throws for it, in the middle of drawing or of an edit.

/** `value` as JSON; undefined for what JSON cannot hold. */
export function jsonOf(value: unknown): string | undefined {
	try {
		return JSON.stringify(value);
	} catch {
		return undefined;
	}
}

const held = new WeakMap<object, boolean>();

/** Whether JSON can hold `value`, which is not changed after this. */
export function isJson(value: unknown): boolean {
	if (typeof value !== 'object' || value === null) return typeof value !== 'bigint';
	const known = held.get(value) ?? jsonOf(value) !== undefined;
	held.set(value, known);
	return known;
}

/** `record` without the fields that JSON cannot hold. */
export const jsonFields = (record: Readonly<Record<string, unknown>>): Record<string, unknown> =>
	Object.fromEntries(Object.entries(record).filter(([, value]) => isJson(value)));
