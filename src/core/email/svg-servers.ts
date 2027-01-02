// Patterns and masks of a mail body's drawing. The PDF writer repeats a tile and sees a shape
// through a mask when both say where they lie in the space of that shape (`data-tile`, `data-mask`),
// so each reference gets a copy of its own, with its units, view box and `href` chain worked out.
// As for `<use>`, chains, copies and what they hold are bounded: a pattern past the bounds is drawn
// as one flat colour and a masked element without its mask, so no text is hidden.

import type { PdfWriter } from './pdf-flow';
import { SvgBounds, type Bounds } from './svg-bounds';
import { USE_LIMITS } from './svg-use';

/** Where an element stands: on the page, in a mask, in a pattern tile, or in a clip or marker. */
type Place = 'page' | 'mask' | 'tile' | 'part';

export const SERVER_LIMITS = {
	/** Masks in masks, and patterns that take their parts from the next. */
	depth: 4,
	hrefs: 8,
	/** Path data copied in one drawing. */
	length: 1_000_000,
	/** Tiles one shape is filled with. */
	tiles: 10_000,
} as const;

/** An area nothing on a page reaches past, for what cannot be measured (text). */
const EVERYWHERE: Bounds = [-1e5, -1e5, 2e5, 2e5];

export interface ServerContext {
	writer: PdfWriter;
	/** Elements the drawings of the message, and the tiles on its pages, may still hold. */
	elements: number;
	tiled: number;
	simplified: boolean;
}

interface Visit {
	element: Element;
	place: Place;
	/** The masks this element is a copy inside of. */
	via: readonly Element[];
}

const TEXT = /^(?:text|tspan)$/;
const local = (value: string | null) =>
	/^url\(\s*['"]?#([^'")\s]+)['"]?\s*\)$/.exec(value ?? '')?.[1];

class Servers {
	readonly #sources = new Map<string, Element>();
	/** The patterns and masks as written: what is drawn has copies of them. */
	readonly #unused: Element[] = [];
	readonly #cost = new Map<Element, { elements: number; length: number }>();
	readonly #bounds: SvgBounds;
	readonly #defs: Element;
	#names = 0;
	#copied = 0;
	#length = 0;
	constructor(
		readonly root: Element,
		readonly context: ServerContext,
		/** The sides of the view box, for percentages. */
		readonly view: readonly number[],
		/** Sources that lost a part: what they cover is drawn without them. */
		readonly incomplete: ReadonlySet<Element>,
	) {
		this.#bounds = new SvgBounds(context.writer);
		this.#defs = this.#create('defs');
		for (const element of context.writer.descendantElements(root)) {
			if (!/^(?:pattern|mask)$/.test(element.localName)) continue;
			this.#unused.push(element);
			const id = element.getAttribute('id');
			if (id && !this.#sources.has(id)) this.#sources.set(id, element);
		}
	}

	run(): void {
		const { childElements } = this.context.writer;
		this.#unmask(this.root);
		const stack: Visit[] = childElements(this.root)
			.reverse()
			.map((element): Visit => ({ element, place: 'page', via: [] }));
		for (let visit = stack.pop(); visit; visit = stack.pop()) {
			const { element, via } = visit;
			const name = element.localName;
			if (name === 'pattern' || name === 'mask') continue;
			const place = name === 'clipPath' || name === 'marker' ? 'part' : visit.place;
			if (element.hasAttribute('mask')) stack.push(...this.#mask(element, place, via));
			for (const paint of ['fill', 'stroke']) this.#paint(element, paint, place);
			for (const child of childElements(element).reverse())
				stack.push({ element: child, place, via });
		}
		for (const source of this.#unused) source.parentNode?.removeChild(source);
		this.root.appendChild(this.#defs);
	}

	#create(name: string): Element {
		return this.root.ownerDocument.createElementNS('http://www.w3.org/2000/svg', name);
	}

	#unmask(element: Element): Visit[] {
		if (element.hasAttribute('mask')) this.context.simplified = true;
		element.removeAttribute('mask');
		return [];
	}

	/** Gives a masked element a mask in its own space; returns the mask's content, still to visit. */
	#mask(element: Element, place: Place, via: readonly Element[]): Visit[] {
		const source = this.#sources.get(local(element.getAttribute('mask')) ?? '');
		if (
			source?.localName !== 'mask' ||
			source.hasAttribute('mask') ||
			source.hasAttribute('clip-path') ||
			place === 'tile' ||
			place === 'part' ||
			this.incomplete.has(source) ||
			via.includes(source) ||
			via.length >= SERVER_LIMITS.depth
		)
			return this.#unmask(element);
		const box = this.#bounds.of(element);
		const inBox = source.getAttribute('maskContentUnits') === 'objectBoundingBox';
		if (inBox && !box) return this.#unmask(element);
		const user = source.getAttribute('maskUnits') === 'userSpaceOnUse';
		// A share of a box without an area is no area, and the mask is then ignored.
		if (!user && box && !(box[2] > 0 && box[3] > 0)) return this.#unmask(element);
		const sides = ['-10%', '-10%', '120%', '120%'];
		let area = this.#area(source, user ? undefined : (box ?? [0, 0, 1, 1]), sides);
		if (area && !user && !box) {
			const [x, y, width, height] = area;
			area = x <= 0 && y <= 0 && x + width >= 1 && y + height >= 1 ? EVERYWHERE : undefined;
		}
		if (!area) return this.#unmask(element);
		if (!(area[2] > 0 && area[3] > 0)) {
			// Nothing shows through a mask without an area.
			element.parentNode?.removeChild(element);
			return [];
		}
		if (!this.#afford(source)) return this.#unmask(element);
		const mask = this.#create('mask');
		mask.setAttribute(
			'data-mask',
			source.getAttribute('mask-type') === 'alpha' ? 'alpha' : 'luminance',
		);
		this.#place(mask, area);
		const content = this.#copy(source);
		if (inBox)
			content.setAttribute(
				'transform',
				`matrix(${[box![2], 0, 0, box![3], box![0], box![1]].join(' ')})`,
			);
		mask.appendChild(content);
		element.setAttribute('mask', this.#refer(mask));
		return [{ element: content, place: 'mask', via: [...via, source] }];
	}

	/** Gives a shape filled or stroked with a pattern a tile in its own space. */
	#paint(element: Element, paint: string, place: Place): void {
		const first = this.#sources.get(local(element.getAttribute(paint)) ?? '');
		if (first?.localName !== 'pattern') return;
		const chain = this.#chain(first);
		const source = chain.find((pattern) => this.context.writer.childElements(pattern).length);
		const tile = source && this.#tile(element, chain, source, place);
		if (tile) element.setAttribute(paint, tile);
		else {
			this.context.simplified = true;
			element.setAttribute(
				paint,
				(source && this.#flat(source)) ?? (TEXT.test(element.localName) ? '#000000' : 'none'),
			);
		}
	}

	/** A pattern and those it refers to with `href`, each once. */
	#chain(first: Element): Element[] {
		const chain: Element[] = [];
		for (let next: Element | undefined = first; next;) {
			if (next.localName !== 'pattern' || chain.includes(next)) break;
			if (chain.push(next) >= SERVER_LIMITS.hrefs) break;
			const href = next.getAttribute('href') ?? '';
			next = href.startsWith('#') ? this.#sources.get(href.slice(1)) : undefined;
		}
		return chain;
	}

	/** The paint of a tile made for `element`, `none` for one without an area. */
	#tile(
		element: Element,
		chain: readonly Element[],
		source: Element,
		place: Place,
	): string | undefined {
		const { writer } = this.context;
		// A tile holds no text and no tile of its own, and a clip or marker may be drawn many times.
		if (place === 'tile' || place === 'part' || this.incomplete.has(source)) return undefined;
		const box = this.#bounds.of(element);
		if (!box || TEXT.test(element.localName)) return undefined;
		const merged = this.#create('pattern');
		for (const name of ['x', 'y', 'width', 'height', 'viewBox', 'preserveAspectRatio'])
			for (const pattern of chain) {
				if (merged.hasAttribute(name) || !pattern.hasAttribute(name)) continue;
				merged.setAttribute(name, pattern.getAttribute(name)!);
			}
		const named = (name: string) =>
			chain.find((pattern) => pattern.hasAttribute(name))?.getAttribute(name) ?? null;
		const user = named('patternUnits') === 'userSpaceOnUse';
		const area = this.#area(merged, user ? undefined : box, ['0', '0', '0', '0']);
		if (!area) return undefined;
		const [, , width, height] = area;
		const transform = named('patternTransform');
		const [a, b, c, d] = this.#bounds.matrix(transform) ?? [NaN, 0, 0, 0];
		if (!(width > 0 && height > 0) || a * d - b * c === 0) return 'none';
		const across = box[2] / (width * Math.hypot(a, b)) + 1;
		const down = box[3] / (height * Math.hypot(c, d)) + 1;
		const { elements } = this.#costOf(source);
		if (!(across * down <= SERVER_LIMITS.tiles) || !this.#afford(source)) return undefined;
		if ((this.context.tiled -= across * down * elements) < 0) return undefined;
		const content = this.#copy(source);
		const view = merged.hasAttribute('viewBox')
			? writer.viewBoxMatrix(merged, width, height)
			: named('patternContentUnits') === 'objectBoundingBox'
				? [box[2], 0, 0, box[3], 0, 0]
				: undefined;
		if (view && !(view[0]! > 0 && view[3]! > 0 && view.every(Number.isFinite))) return 'none';
		if (view) content.setAttribute('transform', `matrix(${view.join(' ')})`);
		const outer = this.#create('g');
		outer.appendChild(content);
		const tile = this.#create('pattern');
		tile.setAttribute('data-tile', '');
		this.#place(tile, area);
		if (transform) tile.setAttribute('patternTransform', transform);
		tile.appendChild(outer);
		const stack = [content];
		for (let next = stack.pop(); next; next = stack.pop()) {
			if (next.localName === 'text') {
				this.context.simplified = true;
				next.parentNode?.removeChild(next);
				continue;
			}
			this.#unmask(next);
			for (const paint of ['fill', 'stroke']) this.#paint(next, paint, 'tile');
			stack.push(...writer.childElements(next));
		}
		return this.#refer(tile);
	}

	/** The first flat colour a pattern draws with, for what cannot be repeated. */
	#flat(source: Element): string | undefined {
		for (const element of this.context.writer.descendantElements(source))
			for (const paint of ['fill', 'stroke']) {
				const value = element.getAttribute(paint);
				if (value && !/^(?:none$|currentcolor$|url\()/i.test(value)) return value;
			}
		return undefined;
	}

	#refer(server: Element): string {
		const id = `data-server-${this.#names++}`;
		server.setAttribute('id', id);
		this.#defs.appendChild(server);
		return `url(#${id})`;
	}

	#place(server: Element, area: Bounds): void {
		for (const [index, name] of ['x', 'y', 'width', 'height'].entries())
			server.setAttribute(name, `${area[index]!}`);
	}

	/** The area of a pattern or mask in user space: shares of `box`, or lengths without one. */
	#area(
		server: Element,
		box: Bounds | undefined,
		otherwise: readonly string[],
	): Bounds | undefined {
		const area = ['x', 'y', 'width', 'height'].map((name, index) => {
			const text = (server.getAttribute(name) ?? otherwise[index]!).trim();
			const match = /^([+-]?(?:\d{1,9}(?:\.\d{0,12})?|\.\d{1,12})(?:e[+-]?\d{1,2})?)(%|px)?$/i.exec(
				text,
			);
			if (!match) return NaN;
			const number = Number(match[1]) / (match[2] === '%' ? 100 : 1);
			const side = index % 2;
			if (box) return number * box[2 + side]! + (index < 2 ? box[side]! : 0);
			return match[2] === '%' ? number * this.view[side]! : number;
		});
		return area.every(Number.isFinite) ? (area as Bounds) : undefined;
	}

	/** A group holding a copy of what `source` holds. */
	#copy(source: Element): Element {
		const group = this.#create('g');
		for (const child of this.context.writer.childElements(source)) {
			if (/^(?:pattern|mask)$/.test(child.localName)) continue;
			group.appendChild(child.cloneNode(true));
		}
		return group;
	}

	#costOf(source: Element): { elements: number; length: number } {
		let cost = this.#cost.get(source);
		if (!cost) {
			cost = { elements: 0, length: 0 };
			for (const element of this.context.writer.descendantElements(source)) {
				cost.elements++;
				cost.length += (element.getAttribute('d') ?? element.getAttribute('points') ?? '').length;
			}
			this.#cost.set(source, cost);
		}
		return cost;
	}

	/** Whether the bounds leave room for one more copy of `source`, which is then counted. */
	#afford(source: Element): boolean {
		const { elements, length } = this.#costOf(source);
		if (elements > USE_LIMITS.perUse) return false;
		this.#copied += elements + 1;
		this.#length += length;
		this.context.elements -= elements + 1;
		return (
			this.#copied <= USE_LIMITS.elements &&
			this.#length <= SERVER_LIMITS.length &&
			this.context.elements >= 0
		);
	}
}

/** Makes the patterns and masks of a styled drawing ready for the PDF writer. */
export function prepareServers(
	root: Element,
	context: ServerContext,
	view: readonly number[],
	incomplete: ReadonlySet<Element>,
): void {
	new Servers(root, context, view, incomplete).run();
}
