/** More levels than a hundred tables in one another have, and few enough to go through them all. */
const MAX_LEVELS = 1000;
const isShallow = (value: unknown, left = MAX_LEVELS): boolean =>
	typeof value !== 'object' ||
	value === null ||
	(left > 0 && Object.values(value).every((item) => isShallow(item, left - 1)));

/**
 * The value of a JSON text, undefined for anything else, and for one that a co-author's editor
 * nested so deep that writing it again would fail.
 */
export function parseJson(text: unknown): unknown {
	if (typeof text !== 'string') return undefined;
	try {
		const value: unknown = JSON.parse(text);
		return isShallow(value) ? value : undefined;
	} catch {
		return undefined;
	}
}

/** Empties what lies more than `left` levels deep. The value is a fresh one of `JSON.parse`. */
function cut(value: unknown, left: number): unknown {
	if (typeof value !== 'object' || value === null) return value;
	if (left === 0) return null;
	const object = value as Record<string, unknown>;
	for (const key of Object.keys(object)) {
		const kept = cut(object[key], left - 1);
		if (kept !== object[key]) object[key] = kept;
	}
	return value;
}

/**
 * The value of a JSON text that holds a list, such as all notes of a document. An entry nested too
 * deep is emptied inside, so that the checks leave out that entry and not the list with it.
 */
export function parseJsonList(text: unknown): unknown {
	if (typeof text !== 'string') return undefined;
	try {
		return cut(JSON.parse(text), MAX_LEVELS);
	} catch {
		return undefined;
	}
}
