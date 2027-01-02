// Which elements of a mail body's drawing are drawn with a gradient or clip path that lost a part, may
// not be drawn as it is written or is not there. On the page that costs a colour or a corner; within a
// mask it can hide what the mask covers.

import type { PdfWriter } from './pdf-flow';

const SERVER = /^(?:linearGradient|radialGradient|clipPath|pattern)$/;
/** A longer chain of references counts as damaged. */
const MAX_CHAIN = 16;

/**
 * Answers for an element of a drawing whether what it refers to, however far, is `suspect`. Patterns
 * are not followed: they are looked at where their tiles are made.
 */
export function damagedServers(
	elements: readonly Element[],
	suspect: (element: Element) => boolean,
	writer: PdfWriter,
): (element: Element) => boolean {
	const servers = new Map<string, Element>();
	/** Browsers take the first of these, the writer the last. */
	const twice = new Set<string>();
	for (const element of elements) {
		const id = writer.elementId(element);
		if (!id) continue;
		if (servers.has(id)) twice.add(id);
		servers.set(id, element);
	}
	const known = new Map<Element, boolean>();
	const follow = (id: string | undefined, depth: number): boolean => {
		const server = id && !twice.has(id) ? servers.get(id) : undefined;
		if (!server || !SERVER.test(server.localName)) return true;
		return server.localName !== 'pattern' && damaged(server, depth + 1);
	};
	const refersTo = (element: Element, depth: number): boolean => {
		const references = ['fill', 'stroke', 'clip-path'].map((name) => element.getAttribute(name));
		if (references.some((value) => value?.startsWith('url(') && follow(writer.urlId(value), depth)))
			return true;
		const href = writer.isGradient(element) ? element.getAttribute('href') : null;
		return href !== null && (!href.startsWith('#') || follow(href.slice(1), depth));
	};
	const damaged = (server: Element, depth: number): boolean => {
		const found = known.get(server);
		if (found !== undefined) return found;
		if (suspect(server) || depth > MAX_CHAIN) return true;
		// One that refers to itself is not drawn as a browser does.
		known.set(server, true);
		const own = [server, ...writer.descendantElements(server)];
		const result = own.some((element) => refersTo(element, depth));
		known.set(server, result);
		return result;
	};
	return (element) => refersTo(element, 0);
}
