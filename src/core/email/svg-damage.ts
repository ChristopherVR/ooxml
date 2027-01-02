// Which elements of a mail body's drawing are drawn with a gradient, clip path or marker that lost a
// part. On the page that costs a colour or a corner; within a mask it can hide what the mask covers.

import type { PdfWriter } from './pdf-flow';

const SERVER = /^(?:linearGradient|radialGradient|clipPath|marker)$/;
/** A longer chain of references counts as damaged. */
const MAX_CHAIN = 16;

/** Answers for an element of a drawing whether what it refers to, however far, is `incomplete`. */
export function damagedServers(
	elements: readonly Element[],
	incomplete: ReadonlySet<Element>,
	writer: PdfWriter,
): (element: Element) => boolean {
	if (!incomplete.size) return () => false;
	const servers = new Map<string, Element>();
	for (const element of elements)
		if (SERVER.test(element.localName)) servers.set(writer.elementId(element), element);
	const known = new Map<Element, boolean>();
	const refersTo = (element: Element, depth: number): boolean =>
		['fill', 'stroke', 'clip-path', 'marker-start', 'marker-end', 'href'].some((name) => {
			const value = element.getAttribute(name);
			const id = name === 'href' ? value?.replace(/^#/, '') : writer.urlId(value);
			const server = id && servers.get(id);
			return server ? damaged(server, depth + 1) : false;
		});
	const damaged = (server: Element, depth: number): boolean => {
		const found = known.get(server);
		if (found !== undefined) return found;
		if (incomplete.has(server) || depth > MAX_CHAIN) return true;
		// A server that refers to itself adds nothing.
		known.set(server, false);
		const own = [server, ...writer.descendantElements(server)];
		const result = own.some((element) => refersTo(element, depth));
		known.set(server, result);
		return result;
	};
	return (element) => refersTo(element, 0);
}
