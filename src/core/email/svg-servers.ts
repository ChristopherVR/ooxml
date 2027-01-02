// Patterns and masks of a mail body's drawing. The PDF writer repeats a tile and sees a shape
// through a mask when both say where they lie in the space of that shape (`data-tile`, `data-mask`),
// so each reference gets a copy of its own, with its units, view box and `href` chain worked out.
// As for `<use>`, chains, copies and what they hold are bounded: a pattern past the bounds is drawn
// as one flat colour. A mask that cannot be drawn as written is left out, with the masks it is a part
// of: what they cover shows whole, so no text is hidden by mistake.

import type { PdfWriter } from './pdf-flow';
import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../geometry/affine';
import { invertAffine } from '../geometry/affine-point';
import { movedBounds, serverArea, SvgBounds, tilesOver, type Bounds } from './svg-bounds';
import { SvgCopies, type CopyBudget } from './svg-copies';
import { damagedServers } from './svg-damage';
import { innerView, type Box } from './svg-view';

export { skippedRulesRepaint } from './svg-rules';

/** Where an element stands: on the page, in a mask, in a pattern tile, or in a clip or marker. */
type Place = 'page' | 'mask' | 'tile' | 'part';

const SERVER_LIMITS = {
	/** Masks in masks, and patterns that take their parts from the next. */
	depth: 4,
	hrefs: 8,
	/** Tiles one shape is filled with. */
	tiles: 10_000,
} as const;

/** Areas a PDF holds well: a mask with a larger or a finer one is left out. */
const LARGEST = 1e6;
const FINEST = 0.01;

export interface ServerContext extends CopyBudget {
	writer: PdfWriter;
	/** Elements the tiles of the message may still repeat. */
	tiled: number;
	simplified: boolean;
}

/** What is known of a drawing whose style is written out. */
export interface ServerFrame {
	/** The sides of the view box, for percentages. */
	view: Box;
	/** The size it is printed at, in pixels. */
	width: number;
	height: number;
	/** What lost a part: what it covers is drawn without it. */
	incomplete: ReadonlySet<Element>;
	/** Whether something may be drawn otherwise than it is written: no mask relies on it. */
	doubtful: (element: Element) => boolean;
	/** Whether the sides of something in a mask or pattern are shares of the view of the drawing. */
	shared: (element: Element) => boolean;
}

interface Visit {
	element: Element;
	place: Place;
	/** The view that percentages here are of. */
	view: Box;
	/** From the space `element` stands in to that of the drawing; `undefined` when it cannot be read. */
	space: AffineMatrix | undefined;
	/** The masks this element is a copy inside of, and the element on the page that they cover. */
	via: readonly Element[];
	masked?: Element | undefined;
}

const TEXT = /^(?:text|tspan)$/;
const ID = 'data-server-';

class Servers {
	readonly #sources = new Map<string, Element>();
	/** The patterns and masks as written: what is drawn has copies of them. */
	readonly #unused: Element[] = [];
	readonly #copies: SvgCopies;
	readonly #bounds: SvgBounds;
	readonly #defs: Element;
	/** The ids of ours that the message names itself: it must not refer to a copy. */
	readonly #taken = new Set<string>();
	readonly #damaged: (element: Element) => boolean;
	#names = 0;
	constructor(
		readonly root: Element,
		readonly context: ServerContext,
		readonly frame: ServerFrame,
	) {
		this.#bounds = new SvgBounds(context.writer, frame.doubtful);
		this.#copies = new SvgCopies(context.writer, context);
		this.#defs = this.#create('defs');
		const elements = context.writer.descendantElements(root);
		this.#damaged = damagedServers(elements, frame.doubtful, context.writer);
		for (const element of elements) {
			for (const { value } of Array.from(element.attributes))
				if (value.includes(ID))
					for (const [id] of value.matchAll(/data-server-\d+/g)) this.#taken.add(id);
			if (!/^(?:pattern|mask)$/.test(element.localName)) continue;
			this.#unused.push(element);
			const id = element.getAttribute('id');
			if (id && !this.#sources.has(id)) this.#sources.set(id, element);
		}
	}

	run(): void {
		const { childElements } = this.context.writer;
		if (this.root.hasAttribute('mask')) this.#unmask(this.root);
		const stack: Visit[] = childElements(this.root)
			.reverse()
			.map((element): Visit => {
				const { view } = this.frame;
				return { element, place: 'page', view, space: IDENTITY_AFFINE, via: [] };
			});
		for (let visit = stack.pop(); visit; visit = stack.pop()) {
			const { element, via, masked, view } = visit;
			const name = element.localName;
			if (name === 'pattern' || name === 'mask') continue;
			const place = name === 'clipPath' || name === 'marker' ? 'part' : visit.place;
			if (masked && this.#damaged(element)) this.#give(masked);
			if (element.hasAttribute('mask')) stack.push(...this.#mask({ ...visit, place }));
			for (const paint of ['fill', 'stroke']) this.#paint(element, paint, place, view, masked);
			const nested = name === 'svg';
			const inner = nested ? innerView(element, view) : view;
			let space = this.#within(visit);
			if (space && nested) space = composeAffine(space, this.#bounds.viewport(element));
			for (const child of childElements(element).reverse())
				stack.push({ element: child, place, view: inner, space, via, masked });
		}
		for (const source of this.#unused) source.parentNode?.removeChild(source);
		this.root.appendChild(this.#defs);
	}

	/** From the space of a visited element, moved by its own `transform`, to that of the drawing. */
	#within({ element, space }: Visit): AffineMatrix | undefined {
		const own = this.#bounds.matrix(element.getAttribute('transform'));
		return own && space && composeAffine(space, own);
	}

	/** All of the drawing that can be seen, in the space of a visited element. */
	#seen(visit: Visit): Bounds | undefined {
		const { root, frame } = this;
		const space = this.#within(visit);
		const fit = this.context.writer.viewBoxMatrix(root, frame.width, frame.height);
		const back = invertAffine(fit);
		const inside = space && invertAffine(space);
		if (!back || !inside) return undefined;
		// It may be printed at another size: what its view box holds and much around it is taken in.
		const [width, height] = frame.view;
		const [x, y, across, down] = movedBounds(back, [0, 0, frame.width, frame.height]);
		const room = 4 * Math.max(width, height, across, down);
		return movedBounds(inside, [x - room, y - room, across + 2 * room, down + 2 * room]);
	}

	#create(name: string): Element {
		return this.root.ownerDocument.createElementNS('http://www.w3.org/2000/svg', name);
	}

	/** Something is not drawn as written: a mask that it is a part of could hide too much. */
	#give(masked: Element | undefined): void {
		this.context.simplified = true;
		masked?.removeAttribute('mask');
	}

	#unmask(element: Element, masked?: Element): Visit[] {
		this.#give(masked);
		element.removeAttribute('mask');
		return [];
	}

	/** Gives a masked element a mask in its own space; returns the mask's content, still to visit. */
	#mask(visit: Visit): Visit[] {
		const { element, place, view, via, masked } = visit;
		const { urlId } = this.context.writer;
		const source = this.#sources.get(urlId(element.getAttribute('mask')) ?? '');
		if (
			source?.localName !== 'mask' ||
			source.hasAttribute('mask') ||
			source.hasAttribute('clip-path') ||
			place === 'tile' ||
			place === 'part' ||
			this.frame.incomplete.has(source) ||
			this.frame.doubtful(source) ||
			(view !== this.frame.view && this.frame.shared(source)) ||
			via.includes(source) ||
			via.length >= SERVER_LIMITS.depth
		)
			return this.#unmask(element, masked);
		const box = this.#bounds.of(element);
		const inBox = source.getAttribute('maskContentUnits') === 'objectBoundingBox';
		if (inBox && !box) return this.#unmask(element, masked);
		const user = source.getAttribute('maskUnits') === 'userSpaceOnUse';
		// A share of a box without an area is no area, and the mask is then ignored.
		if (!user && box && !(box[2] > 0 && box[3] > 0)) return this.#unmask(element, masked);
		const sides = ['-10%', '-10%', '120%', '120%'];
		const shares = user ? undefined : (box ?? ([0, 0, 1, 1] as Bounds));
		let area = serverArea(source, shares, view, sides);
		if (area && !user && !box) {
			const [x, y, width, height] = area;
			area = x <= 0 && y <= 0 && x + width >= 1 && y + height >= 1 ? this.#seen(visit) : undefined;
		}
		// A size below zero is an error, which leaves the mask out.
		if (!area || area[2] < 0 || area[3] < 0) return this.#unmask(element, masked);
		if (area.some((side) => Math.abs(side) > LARGEST)) return this.#unmask(element, masked);
		if (area.slice(2).some((side) => side > 0 && side < FINEST))
			return this.#unmask(element, masked);
		if (!area[2] || !area[3]) {
			// Nothing shows through a mask without an area.
			element.parentNode?.removeChild(element);
			return [];
		}
		const content = this.#copies.make(source);
		if (!content) return this.#unmask(element, masked);
		const mask = this.#create('mask');
		const alpha = source.getAttribute('mask-type')?.toLowerCase() === 'alpha';
		mask.setAttribute('data-mask', alpha ? 'alpha' : 'luminance');
		this.#place(mask, area);
		if (inBox) {
			const [x, y, width, height] = box!;
			content.setAttribute('transform', `matrix(${width} 0 0 ${height} ${x} ${y})`);
		}
		mask.appendChild(content);
		element.setAttribute('mask', this.#refer(mask));
		return [
			{
				element: content,
				place: 'mask',
				view,
				space: this.#within(visit),
				via: [...via, source],
				masked: masked ?? element,
			},
		];
	}

	/** Gives a shape filled or stroked with a pattern a tile in its own space. */
	#paint(
		element: Element,
		paint: string,
		place: Place,
		view: Box,
		masked: Element | undefined,
	): void {
		const { childElements, urlId } = this.context.writer;
		const first = this.#sources.get(urlId(element.getAttribute(paint)) ?? '');
		if (first?.localName !== 'pattern') return;
		const chain = this.#chain(first);
		const source = chain.find((pattern) => childElements(pattern).length);
		const tile = source && this.#tile(element, paint, chain, source, place, view, masked);
		if (tile) return element.setAttribute(paint, tile);
		this.#give(masked);
		// One colour of a pattern may be that of the paper, which would hide the text.
		const text = TEXT.test(element.localName);
		const flat = text ? '#000000' : source && this.#copies.of(source).color;
		element.setAttribute(paint, flat ?? 'none');
	}

	/** A pattern and those it refers to with `href`, each once. */
	#chain(first: Element): Element[] {
		const chain: Element[] = [];
		for (let next: Element | undefined = first; next;) {
			if (next.localName !== 'pattern' || chain.includes(next)) break;
			if (chain.push(next) >= SERVER_LIMITS.hrefs) break;
			const href: string = next.getAttribute('href') ?? '';
			next = href.startsWith('#') ? this.#sources.get(href.slice(1)) : undefined;
		}
		return chain;
	}

	/** The paint of a tile made for `element`, `none` for one without an area. */
	#tile(
		element: Element,
		paint: string,
		chain: readonly Element[],
		source: Element,
		place: Place,
		view: Box,
		masked: Element | undefined,
	): string | undefined {
		const { context } = this;
		const { writer } = context;
		// A tile holds no text and no tile of its own, and a clip or marker may be drawn many times.
		if (place === 'tile' || place === 'part' || this.frame.incomplete.has(source)) return undefined;
		const shared = view !== this.frame.view && this.frame.shared(source);
		if (masked && (shared || chain.some(this.frame.doubtful))) this.#give(masked);
		const box = this.#bounds.of(element);
		if (!box || TEXT.test(element.localName)) return undefined;
		const named = (name: string) =>
			chain.find((pattern) => pattern.hasAttribute(name))?.getAttribute(name) ?? null;
		const merged = this.#create('pattern');
		for (const name of ['x', 'y', 'width', 'height', 'viewBox', 'preserveAspectRatio']) {
			const value = named(name);
			if (value !== null) merged.setAttribute(name, value);
		}
		const user = named('patternUnits') === 'userSpaceOnUse';
		const area = serverArea(merged, user ? undefined : box, view, ['0', '0', '0', '0']);
		if (!area) return undefined;
		const [, , width, height] = area;
		const transform = named('patternTransform');
		const matrix = this.#bounds.matrix(transform);
		if (!matrix) return undefined;
		if (!(width > 0 && height > 0) || matrix[0] * matrix[3] === matrix[1] * matrix[2])
			return 'none';
		// An outline reaches past the shape, at its corners by more than half its width.
		const line =
			paint === 'stroke' ? 2 * Math.abs(writer.number(element.getAttribute('stroke-width'), 1)) : 0;
		const painted: Bounds = [box[0] - line, box[1] - line, box[2] + 2 * line, box[3] + 2 * line];
		const tiles = tilesOver(painted, matrix, width, height);
		const drawn = tiles * this.#copies.of(source).elements;
		if (!(tiles <= SERVER_LIMITS.tiles && drawn <= context.tiled)) return undefined;
		const content = this.#copies.make(source, chain);
		if (!content) return undefined;
		context.tiled -= drawn;
		const fit = merged.hasAttribute('viewBox')
			? writer.viewBoxMatrix(merged, width, height)
			: named('patternContentUnits') === 'objectBoundingBox'
				? [box[2], 0, 0, box[3], 0, 0]
				: undefined;
		if (fit && !(fit[0]! > 0 && fit[3]! > 0 && fit.every(Number.isFinite))) return 'none';
		if (fit) content.setAttribute('transform', `matrix(${fit.join(' ')})`);
		const outer = this.#create('g');
		outer.appendChild(content);
		const tile = this.#create('pattern');
		tile.setAttribute('data-tile', '');
		this.#place(tile, area);
		if (transform) tile.setAttribute('patternTransform', `matrix(${matrix.join(' ')})`);
		tile.appendChild(outer);
		const stack = [content];
		for (let next = stack.pop(); next; next = stack.pop()) {
			if (next.localName === 'text') {
				this.#give(masked);
				next.parentNode?.removeChild(next);
				continue;
			}
			if (masked && this.#damaged(next)) this.#give(masked);
			if (next.hasAttribute('mask')) this.#unmask(next, masked);
			for (const inner of ['fill', 'stroke']) this.#paint(next, inner, 'tile', view, masked);
			stack.push(...writer.childElements(next));
		}
		return this.#refer(tile);
	}

	#refer(server: Element): string {
		let id: string;
		do id = `${ID}${this.#names++}`;
		while (this.#taken.has(id));
		server.setAttribute('id', id);
		this.#defs.appendChild(server);
		return `url(#${id})`;
	}

	#place(server: Element, area: Bounds): void {
		for (const [index, name] of ['x', 'y', 'width', 'height'].entries())
			server.setAttribute(name, `${area[index]!}`);
	}
}

/** Makes the patterns and masks of a styled drawing ready for the PDF writer. */
export function prepareServers(root: Element, context: ServerContext, frame: ServerFrame): void {
	new Servers(root, context, frame).run();
}
