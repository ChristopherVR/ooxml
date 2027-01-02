// The markers of a mail body's drawing. The PDF writer draws what a marker holds again at each end
// of every line that names it, so what they draw counts in the budget of the copies.

import type { PdfWriter } from './pdf-flow';
import { markupLength } from './svg-use';

/** What an element costs to draw besides the characters it is written with. */
const ELEMENT = 50;
const MAX_LINKS = 16;

/** Takes the markers off the lines that go past what the copies of a message may still hold. */
export function boundMarkers(
	root: Element,
	context: { writer: PdfWriter; copied: number; simplified: boolean },
): void {
	const { writer } = context;
	const elements = writer.descendantElements(root);
	// The writer draws the last element of an id.
	const servers = new Map(elements.map((element) => [writer.elementId(element), element]));
	const weights = new Map<Element, number>();
	/** An element and all it holds. */
	const weigh = (server: Element): number => {
		let weight = weights.get(server);
		if (weight === undefined) {
			weight = [server, ...writer.descendantElements(server)].reduce(
				(sum, element) => sum + ELEMENT + markupLength(element),
				0,
			);
			weights.set(server, weight);
		}
		return weight;
	};
	/** What a colour is read from: a gradient with those it refers to. */
	const paint = (value: string | null): number => {
		let weight = 0;
		let next = servers.get(writer.urlId(value) ?? '');
		for (let link = 0; next && writer.isGradient(next) && link < MAX_LINKS; link++) {
			weight += weigh(next);
			const href: string = next.getAttribute('href') ?? '';
			next = href.startsWith('#') ? servers.get(href.slice(1)) : undefined;
		}
		return weight;
	};
	const costs = new Map<Element, number>();
	const cost = (marker: Element): number => {
		let found = costs.get(marker);
		if (found === undefined) {
			found = weigh(marker);
			for (const element of writer.descendantElements(marker))
				found += paint(element.getAttribute('fill')) + paint(element.getAttribute('stroke'));
			costs.set(marker, found);
		}
		return found;
	};
	for (const element of elements)
		for (const name of ['marker-start', 'marker-end']) {
			const marker = servers.get(writer.urlId(element.getAttribute(name)) ?? '');
			if (marker?.localName !== 'marker') continue;
			const taken = cost(marker);
			if (taken <= context.copied) context.copied -= taken;
			else {
				element.removeAttribute(name);
				context.simplified = true;
			}
		}
}
