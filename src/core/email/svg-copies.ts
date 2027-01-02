// The copies of patterns and masks made for the shapes that use them, and the bounds on them.

import type { PdfWriter } from './pdf-flow';
import { markupLength, USE_LIMITS } from './svg-use';

/** What the drawings of a message may still hold: elements, and characters that are copied. */
export interface CopyBudget {
	elements: number;
	copied: number;
}

interface Cost {
	elements: number;
	length: number;
	/** The first flat colour it draws with. */
	color?: string;
}

export class SvgCopies {
	readonly #cost = new Map<Element, Cost>();
	#elements = 0;
	constructor(
		readonly writer: PdfWriter,
		readonly budget: CopyBudget,
	) {}

	/** What a copy of what `source` holds takes; `source` itself is read again for each. */
	of(source: Element): Cost {
		let cost = this.#cost.get(source);
		if (cost) return cost;
		cost = { elements: 0, length: markupLength(source) };
		for (const element of this.writer.descendantElements(source)) {
			cost.elements++;
			cost.length += markupLength(element);
			for (const paint of ['fill', 'stroke']) {
				const value = element.getAttribute(paint);
				if (value && !/^(?:none$|currentcolor$|url\()/i.test(value)) cost.color ??= value;
			}
		}
		this.#cost.set(source, cost);
		return cost;
	}

	/**
	 * A group holding a copy of what `source` holds, or `undefined` past the bounds. It is counted
	 * with `chain`, the elements it takes other parts from.
	 */
	make(source: Element, chain: readonly Element[] = []): Element | undefined {
		const { budget } = this;
		const { elements, length: own } = this.of(source);
		const length = chain.reduce(
			(sum, element) => (element === source ? sum : sum + markupLength(element)),
			own,
		);
		if (
			elements > USE_LIMITS.perUse ||
			this.#elements + elements >= USE_LIMITS.elements ||
			elements >= budget.elements ||
			length > budget.copied
		)
			return undefined;
		this.#elements += elements + 1;
		budget.elements -= elements + 1;
		budget.copied -= length;
		const group = source.ownerDocument.createElementNS('http://www.w3.org/2000/svg', 'g');
		for (const child of this.writer.childElements(source))
			if (!/^(?:pattern|mask)$/.test(child.localName)) group.appendChild(child.cloneNode(true));
		return group;
	}
}
