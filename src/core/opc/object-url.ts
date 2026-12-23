/** What an address is by its scheme alone, for a viewer that decides whether to ask for it. */

// The scheme, then the page's origin and a UUID; nothing in one needs a space, a control
// character or a quote.
const OBJECT_URL = new RegExp('^blob:[^\\s\\u0000-\\u001f\\u007f"\'\\\\<>]{1,2048}$', 'u');

/** Whether `value` is an object URL (`blob:`), which only the page itself can make. */
export function isObjectUrl(value: unknown): value is string {
	return typeof value === 'string' && value.startsWith('blob:') && OBJECT_URL.test(value);
}

/**
 * Whether a browser that loads `value` asks another host for it: an `http(s)` address or a
 * `//host` one. Read as a URL parser reads it, which drops what stands before the scheme and any
 * line break or tab inside it.
 */
export function isWebResourceUrl(value: unknown): value is string {
	if (typeof value !== 'string') return false;
	let head = '';
	for (let at = 0; at < value.length && head.length < 6; at++) {
		const code = value.charCodeAt(at);
		if (code === 9 || code === 10 || code === 13 || (code <= 32 && head === '')) continue;
		head += value[at]!;
	}
	return /^(?:https?:|[\\/]{2})/iu.test(head);
}
