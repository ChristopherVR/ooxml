// `<use>` of an element of the same drawing, written out as a group holding a copy of it. Only
// local `#id` references are followed. Nested `<use>` grows exponentially (each level can refer
// to the one below twice), so the depth of a chain, the uses expanded and the elements copied are
// all bounded, and a reference to an element that holds the `<use>` or is already being copied is
// a cycle and is left out.

export const USE_LIMITS = {
	/** Longest chain of uses inside copies of each other. */
	depth: 6,
	/** Uses expanded in one drawing. */
	uses: 256,
	/** Elements copied in one drawing, and in one copy. */
	elements: 2000,
	perUse: 500,
	/** Elements read to find the ones that have an id. */
	scanned: 20_000,
} as const;

/**
 * The characters a copy of `element` itself has to be read from again: its attributes and its text.
 * A picture's address is not read twice.
 */
export function markupLength(element: Element): number {
	let length = 0;
	for (const { name, value } of Array.from(element.attributes))
		if (name !== 'href' || element.localName !== 'image') length += value.length;
	for (const node of Array.from(element.childNodes))
		if (node.nodeType === 3) length += node.nodeValue?.length ?? 0;
	return length;
}

const children = (element: Element): Element[] =>
	Array.from(element.childNodes).filter((node): node is Element => node.nodeType === 1);

export class UseExpander {
	/** Read before any element is taken out of the drawing: a symbol is dropped before it is used. */
	readonly #ids = new Map<string, Element>();
	#uses = 0;
	#copied = 0;

	constructor(
		root: Element,
		/** The characters the copies of a message may still hold. */
		readonly budget: { copied: number },
	) {
		const ids = this.#ids;
		const stack = [root];
		for (let seen = 0, next = stack.pop(); next; next = stack.pop()) {
			if (++seen > USE_LIMITS.scanned) break;
			const id = next.getAttribute('id');
			if (id && !ids.has(id)) ids.set(id, next);
			stack.push(...children(next).reverse());
		}
	}

	/**
	 * The group that stands for `use` (holding a copy of what it refers to), the id it refers to and
	 * the symbol whose children the group holds, or `undefined` when there is nothing to draw. `via`
	 * holds the ids already being copied.
	 */
	expand(
		use: Element,
		via: readonly string[],
	): { group: Element; id: string; symbol: Element | undefined } | undefined {
		const href = use.getAttribute('href') ?? '';
		const id = href.startsWith('#') ? href.slice(1) : '';
		if (!id || via.length >= USE_LIMITS.depth || via.includes(id)) return undefined;
		if (++this.#uses > USE_LIMITS.uses) return undefined;
		const target = this.#ids.get(id);
		if (!target) return undefined;
		for (let up = use.parentNode; up; up = up.parentNode) if (up === target) return undefined;
		const symbol = target.localName === 'symbol' ? target : undefined;
		const sources = symbol ? children(symbol) : [target];
		let count = 0;
		// The style of a symbol is read for each of its copies.
		let length = symbol ? markupLength(symbol) : 0;
		const stack = [...sources];
		for (let next = stack.pop(); next; next = stack.pop()) {
			if (++count > USE_LIMITS.perUse) return undefined;
			length += markupLength(next);
			stack.push(...children(next));
		}
		if (length > this.budget.copied || (this.#copied += count) > USE_LIMITS.elements)
			return undefined;
		this.budget.copied -= length;
		const group = use.ownerDocument.createElementNS('http://www.w3.org/2000/svg', 'g');
		for (const source of sources) {
			const copy = source.cloneNode(true) as Element;
			// A copy has no id of its own: a second one would answer a later lookup.
			const walk = [copy];
			for (let next = walk.pop(); next; next = walk.pop()) {
				next.removeAttribute('id');
				walk.push(...children(next));
			}
			group.appendChild(copy);
		}
		return { group, id, symbol };
	}
}
