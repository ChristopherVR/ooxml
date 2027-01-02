// A mail body's drawing without the parts of the printer for patterns, masks and markers, for when
// those cannot be loaded: patterns are one flat colour, what a mask covers shows whole and lines
// have no markers, as for those that are past their bounds.

import type { PdfWriter } from './pdf-flow';

interface PlainContext {
	writer: PdfWriter;
	simplified: boolean;
}

/** The colour an element of a pattern is filled or drawn with, when it is a plain one. */
export function flatColor(element: Element): string | undefined {
	return ['fill', 'stroke']
		.map((paint) => element.getAttribute(paint) ?? '')
		.find((value) => value && !/^(?:none$|currentcolor$|url\()/i.test(value));
}

/** Draws patterns as one colour each, and nothing through a mask. */
export function plainServers(root: Element, context: PlainContext): void {
	const { descendantElements, urlId } = context.writer;
	const elements = [root, ...descendantElements(root)];
	const colors = new Map<string, string | undefined>();
	const servers = elements.filter(({ localName }) => /^(?:pattern|mask)$/.test(localName));
	for (const server of servers) {
		const id = server.getAttribute('id');
		if (server.localName !== 'pattern' || !id || colors.has(id)) continue;
		let color: string | undefined;
		for (const element of descendantElements(server)) if ((color = flatColor(element))) break;
		colors.set(id, color);
	}
	for (const server of servers) server.parentNode?.removeChild(server);
	for (const element of elements) {
		element.removeAttribute('mask');
		for (const paint of ['fill', 'stroke']) {
			const id = urlId(element.getAttribute(paint)) ?? '';
			if (!colors.has(id)) continue;
			// One colour of a pattern may be that of the paper, which would hide the text.
			const text = /^(?:text|tspan)$/.test(element.localName);
			element.setAttribute(paint, text ? '#000000' : (colors.get(id) ?? 'none'));
		}
	}
	context.simplified = true;
}

/** Takes the markers off all lines: how much they draw is not known. */
export function plainMarkers(root: Element, context: PlainContext): void {
	for (const element of [root, ...context.writer.descendantElements(root)])
		for (const name of ['marker-start', 'marker-mid', 'marker-end'])
			if (element.hasAttribute(name)) {
				element.removeAttribute(name);
				context.simplified = true;
			}
}
