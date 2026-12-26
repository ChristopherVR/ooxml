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
