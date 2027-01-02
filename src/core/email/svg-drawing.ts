// An `<svg>` of a mail body ready for the PDF writer, which reads the plain attributes of the
// drawings this library writes. Here the CSS an author relies on is written out: `style` and
// `<style>` rules over presentation attributes, inherited properties on the shapes that use them,
// percentages against the view box and collapsed white space. What the writer cannot draw is
// taken out and reported. The markup is hostile input: sizes, references and nesting are bounded.

import type { PdfImageResource } from '../pdf/write/index';
import type { EmailBlock, EmailInline } from './html-blocks';
import type { EmailStyleSheet } from './html-style';
import type { PdfWriter } from './pdf-flow';
import { parseDeclarations, readStyleRules, styleSheets } from '../text/css-rules';
import { simpleSelector } from './html-style';
import { OptionalParts } from './optional-parts';
import { percent, pixels, plainLengths } from './svg-lengths';
import { SVG_MARKUP_LIMITS, svgXml } from './svg-markup';
import {
	fontSize,
	INHERITED,
	MAX_VALUE,
	OWN,
	PROPERTIES,
	shortTransform,
	SvgStyles,
	unreadable,
	unreadableStop,
	type Properties,
} from './svg-style';
import { plainMarkers, plainServers } from './svg-plain';
import { markupLength, UseExpander } from './svg-use';
import { innerView, viewBox, viewSize, type Box } from './svg-view';

type EmailDrawingInline = Extract<EmailInline, { kind: 'drawing' }>;

export interface EmailDrawing {
	root: Element;
	images: ReadonlyMap<string, PdfImageResource>;
	/** Its width in user units when it has no view box. */
	width: number;
}

interface SvgContext {
	writer: PdfWriter;
	sheet: EmailStyleSheet;
	pictures: { resolve(src: string): PdfImageResource | undefined };
	parts: OptionalParts;
	/** Whether rules that are not applied may be for a part of a drawing, once it is asked. */
	repainted?: boolean;
	/** Elements the message's drawings may still hold. */
	elements: number;
	/** Elements of pattern tiles a reader of the message may still have to draw. */
	tiled: number;
	/** Characters the copies made for `<use>`, patterns and masks may still hold. */
	copied: number;
	/** Set when something was left out of a drawing. */
	simplified: boolean;
}

/** The elements all drawings of a message may hold together. */
export const MAX_DRAWING_ELEMENTS = 10_000;
/** Bounds on what is read again for every shape that refers to it. */
const MAX_REUSED_LENGTH = 4608;
const MAX_REUSED_CHILDREN = 32;
const MAX_GRADIENT_STOPS = 64;
/** Elements the pattern tiles of a message may hold together, each counted as often as it repeats. */
const MAX_TILED_ELEMENTS = 500_000;
const MAX_COPIED_LENGTH = 2_000_000;
/** What is read once for each shape and may be as long as it is (`MAX_VALUE`). */
const isLong = (name: string, element: Element): boolean =>
	name === 'd' ||
	name === 'points' ||
	name === 'style' ||
	(name === 'href' && element.localName === 'image') ||
	(TEXT.has(element.localName) && (name === 'x' || name === 'y'));

const SHAPES = new Set(['path', 'rect', 'circle', 'ellipse', 'line', 'polyline', 'polygon']);
const TEXT = new Set(['text', 'tspan']);
const RESOURCES = new Set([
	'defs',
	'clipPath',
	'marker',
	'linearGradient',
	'radialGradient',
	'stop',
	'mask',
	'pattern',
]);
/** Drawn only where something refers to them; what refers to them is reported. */
const UNUSED = new Set(['symbol', 'filter', 'view']);
/** What others are drawn through or with: a part missing there changes what they look like. */
const SERVERS = new Set([
	'mask',
	'pattern',
	'clipPath',
	'marker',
	'linearGradient',
	'radialGradient',
]);
/** The reader of style sheets, which came with the mail: `svg-rules` is handed it. */
const STYLES = { parseDeclarations, readStyleRules, simpleSelector, styleSheets };
const RATIO = 'preserveAspectRatio';

interface Visit {
	element: Element;
	inherited: Properties;
	/** Inside a clip path or marker. */
	reused: boolean;
	box: Box;
	/** The ids of the `<use>` targets this element is a copy inside of. */
	via?: readonly string[];
}

/** The elements around `element`, itself included, that something else is drawn with. */
function* serversOf(element: Element): Generator<Element> {
	for (let up: Node | null = element; up; up = up.parentNode)
		if (SERVERS.has(up.nodeName)) yield up as Element;
}

class Preparation {
	readonly images = new Map<string, PdfImageResource>();
	/** Whether a shape is filled with a pattern or seen through a mask (`svg-servers`). */
	served = false;
	/** The `SERVERS` that lost a part, or a colour, that cannot be drawn. */
	readonly incomplete = new Set<Element>();
	/** Whether a line has a marker (`svg-markers`). */
	marked = false;
	/** What may be drawn otherwise than it is written, with the `SERVERS` that hold it. */
	readonly doubtful = new Set<Element>();
	/** The `SERVERS` with sides or places that are shares of the view of the drawing. */
	readonly shares = new Set<Element>();
	readonly #styles: SvgStyles;
	#nested = false;
	#stops = 0;
	#reused = 0;
	/** The view box of the drawing. */
	readonly view: Box;
	/** The style of a symbol, for the element that stands for it: no rule names that one. */
	readonly #symbols = new Map<Element, Properties>();
	readonly #uses: UseExpander;
	constructor(
		readonly root: Element,
		readonly context: SvgContext,
		width: number,
		height: number,
		/** What is drawn as written, for a drawing with masks. */
		readonly exact?: typeof import('./svg-exact'),
	) {
		this.view = viewSize(root) ?? viewBox(width, height);
		this.#uses = new UseExpander(root, context);
		this.#styles = new SvgStyles(context, (element) => this.#report(element), exact);
	}

	run(inherited: Properties): void {
		const stack: Visit[] = [{ element: this.root, inherited, reused: false, box: this.view }];
		for (let visit = stack.pop(); visit; visit = stack.pop()) {
			const next = this.#element(visit);
			for (let index = next.length - 1; index >= 0; index--) stack.push(next[index]!);
		}
		// Masks and patterns are measured where they are used; others are in one view or in doubt.
		if (this.#nested)
			for (const server of this.shares)
				if (!/^(?:mask|pattern)$/.test(server.localName)) this.doubtful.add(server);
	}

	/** `element` may be drawn otherwise than it is written: no mask relies on it. */
	#doubt(element: Element): void {
		this.doubtful.add(element);
		for (const server of serversOf(element)) this.doubtful.add(server);
	}

	#drop(element: Element, report = true): Visit[] {
		if (report) this.#report(element);
		element.parentNode?.removeChild(element);
		return [];
	}

	/** Something in or of `element` is left out: what is drawn through it is drawn without it. */
	#report(element: Element): void {
		this.context.simplified = true;
		this.#doubt(element);
		for (const server of serversOf(element)) this.incomplete.add(server);
	}

	/** Takes out or shortens what would be read again and again, however long it is. */
	#shorten(element: Element): void {
		if (element.attributes.length > SVG_MARKUP_LIMITS.maxAttributes) this.#report(element);
		for (const { name, value } of Array.from(element.attributes)) {
			if (value.length <= MAX_VALUE || isLong(name, element) || PROPERTIES.has(name)) continue;
			const short = /transform$/i.test(name)
				? shortTransform(this.context.writer, value)
				: undefined;
			if (short) element.setAttribute(name, short);
			else element.removeAttribute(name);
			if (short) this.#doubt(element);
			else if (name !== 'class') this.#report(element);
		}
	}

	#create(name: string): Element {
		return this.root.ownerDocument.createElementNS('http://www.w3.org/2000/svg', name);
	}

	/** Writes out the style of one element; returns its children, still to visit. */
	#element(visit: Visit): Visit[] {
		const { element, inherited, reused } = visit;
		const name = element.localName;
		if (UNUSED.has(name)) return this.#drop(element, false);
		if (--this.context.elements < 0) return this.#drop(element);
		this.#shorten(element);
		if (name === 'a') return this.#link(visit);
		if (name === 'use') return this.#use(visit);
		const container = name === 'g' || name === 'svg' || RESOURCES.has(name);
		const styled = SHAPES.has(name) || TEXT.has(name);
		if (!container && !styled && name !== 'image') return this.#drop(element);
		if (name === 'stop' && ++this.#stops > MAX_GRADIENT_STOPS) return this.#drop(element);
		if (reused) {
			if (++this.#reused > MAX_REUSED_CHILDREN || markupLength(element) > MAX_REUSED_LENGTH)
				return this.#drop(element);
		}
		const symbol = this.#symbols.get(element);
		const own = symbol ?? this.#styles.read(element);
		// What only others draw with is there even when it is not displayed.
		const server = name === 'mask' || name === 'pattern';
		if (own.display === 'none' && !server) return this.#drop(element, false);
		const values: Properties = { ...inherited };
		for (const property of INHERITED) if (own[property]) values[property] = own[property];
		const size = Number.parseFloat(inherited['font-size'] ?? '') || 16;
		if (own['font-size']) values['font-size'] = fontSize(own['font-size'], size);
		if (!container && /^(?:hidden|collapse)$/.test(values.visibility ?? ''))
			return this.#drop(element, false);
		if (own.filter && own.filter !== 'none') this.#report(element);
		if (name === 'stop' ? unreadableStop(own) : styled && unreadable(values)) this.#report(element);
		if (own.mask === 'none') delete own.mask;
		if (own.mask || server) this.served = true;
		for (const property of PROPERTIES) element.removeAttribute(property);
		element.removeAttribute('style');
		for (const property of OWN)
			if (own[property] && property !== 'filter') element.setAttribute(property, own[property]);
		if (name === 'marker') this.marked = true;
		if (styled) this.#inherit(element, values, visit);
		const nested = name === 'svg' && element !== this.root;
		if (nested) this.#nest(element, visit.box, size);
		if (name === 'image') this.#plain(element, visit.box, size);
		if (
			this.#styles.strange.has(element) ||
			this.exact?.isExact(element, this.context.writer) === false
		)
			this.#doubt(element);
		if (name === 'image') return this.#image(element);
		if (TEXT.has(name)) this.#text(element);
		const inside = reused || name === 'clipPath' || name === 'marker';
		const box = nested ? innerView(element, visit.box) : visit.box;
		return this.context.writer.childElements(element).map((child) => ({
			element: child,
			inherited: values,
			reused: inside,
			box,
			...(visit.via && { via: visit.via }),
		}));
	}

	/** Writes the inherited properties on a shape or text, and its percentages as numbers. */
	#inherit(element: Element, values: Properties, { reused, box }: Visit): void {
		const size = Number.parseFloat(values['font-size'] ?? '') || 16;
		for (const property of INHERITED) {
			const value = values[property];
			// A marker drawn on a marker would never end.
			if (!value || property === 'visibility' || (reused && property.startsWith('marker')))
				continue;
			const length = /^(?:stroke-width|stroke-dashoffset|letter-spacing)$/.test(property);
			const share = property === 'stroke-width' ? percent(value) : undefined;
			element.setAttribute(
				property,
				share !== undefined ? `${box[2] * share}` : length ? pixels(value, size) : value,
			);
		}
		this.#plain(element, box, size);
	}

	/** A drawing within a drawing fills the view around it where it does not say its size. */
	#nest(element: Element, box: Box, size: number): void {
		this.#nested = true;
		for (const [side, name] of (['width', 'height'] as const).entries()) {
			const value = element.getAttribute(name);
			if (value === null || /^\s*auto\s*$/i.test(value)) {
				element.setAttribute(name, `${box[side as 0 | 1]}`);
				if (box === this.view) for (const server of serversOf(element)) this.shares.add(server);
				else this.#doubt(element);
			}
		}
		this.#plain(element, box, size);
	}

	/** Writes the sides and places of an element as plain numbers. */
	#plain(element: Element, box: Box, size: number): void {
		const { shares, unread } = plainLengths(element, box, size);
		if (unread) this.#doubt(element);
		if (!shares) return;
		// The shares of a mask are of the view around what it covers, which may be another one.
		if (box !== this.view) this.#doubt(element);
		else for (const server of serversOf(element)) this.shares.add(server);
	}

	/** A link draws what it holds. */
	#link(visit: Visit): Visit[] {
		const { element } = visit;
		const parent = element.parentNode;
		if (!parent) return [];
		const group = this.#create(TEXT.has(parent.nodeName) ? 'tspan' : 'g');
		if (this.exact?.isExact(element, this.context.writer) === false)
			this.#styles.strange.add(group);
		for (const name of ['class', 'style', ...PROPERTIES]) {
			const value = element.getAttribute(name);
			if (value) group.setAttribute(name, value);
		}
		while (element.firstChild) group.appendChild(element.firstChild);
		parent.replaceChild(group, element);
		return [{ ...visit, element: group }];
	}

	/**
	 * A `<use>` of an element of this drawing draws a copy of it, moved by `x` and `y`. A symbol with
	 * a view box is scaled to the size of the `<use>`, else its own, else that of the view around it.
	 */
	#use(visit: Visit): Visit[] {
		const { element } = visit;
		const parent = element.parentNode;
		const expanded = parent && this.#uses.expand(element, visit.via ?? []);
		if (!expanded) return this.#drop(element);
		const { group, id, symbol } = expanded;
		if (this.exact?.isExact(element, this.context.writer) === false)
			this.#styles.strange.add(group);
		const size = Number.parseFloat(visit.inherited['font-size'] ?? '') || 16;
		const length = (raw: string | null, side: 0 | 1): number | undefined => {
			const text = raw?.trim();
			if (!text || /^auto$/i.test(text)) return undefined;
			const percent = /^(-?\d+(?:\.\d+)?)%$/.exec(text);
			const value = percent
				? (visit.box[side] * Number(percent[1])) / 100
				: Number(pixels(text, size));
			if (Number.isFinite(value)) return value;
			this.context.simplified = true;
			return undefined;
		};
		for (const name of ['class', 'style', ...PROPERTIES]) {
			const value = element.getAttribute(name);
			if (value) group.setAttribute(name, value);
		}
		const x = length(element.getAttribute('x'), 0) ?? 0;
		const y = length(element.getAttribute('y'), 1) ?? 0;
		const move = `translate(${x} ${y})`;
		group.setAttribute('transform', `${element.getAttribute('transform') ?? ''} ${move}`.trim());
		if (symbol) {
			const view = this.#create(viewSize(symbol) ? 'svg' : 'g');
			// The copy is drawn, whatever hides the symbol itself.
			this.#symbols.set(view, { ...this.#styles.read(symbol, view), display: undefined });
			while (group.firstChild) view.appendChild(group.firstChild);
			group.appendChild(view);
			if (view.localName === 'svg') {
				for (const [side, name] of (['width', 'height'] as const).entries()) {
					const at = side as 0 | 1;
					const given =
						length(element.getAttribute(name), at) ?? length(symbol.getAttribute(name), at);
					view.setAttribute(name, `${given ?? visit.box[at]}`);
				}
				for (const name of ['viewBox', 'preserveAspectRatio', 'overflow']) {
					const value = symbol.getAttribute(name);
					if (value) view.setAttribute(name, value);
				}
			}
		}
		parent.replaceChild(group, element);
		return [{ ...visit, element: group, via: [...(visit.via ?? []), id] }];
	}

	#image(element: Element): Visit[] {
		// What it holds is not drawn, nor counted.
		while (element.firstChild) element.removeChild(element.firstChild);
		const src = element.getAttribute('href') ?? '';
		// A picture on the web is reported by the resolver, never fetched.
		const resource = /^(?:cid|data|https?):/i.test(src)
			? this.context.pictures.resolve(src)
			: undefined;
		if (!resource) return this.#drop(element);
		// A short name, so the writer does not compare megabytes of data.
		const [width, height] = ['width', 'height'].map((side) => Number(element.getAttribute(side)));
		const fits =
			Math.abs(width! * resource.height - height! * resource.width) <=
			0.01 * width! * resource.height;
		// The writer stretches a picture over its sides, and draws none without them.
		if (!(width! > 0 && height! > 0 && (fits || /^none/.test(element.getAttribute(RATIO) ?? ''))))
			this.#doubt(element);
		const name = `picture-${this.images.size}`;
		element.setAttribute('href', name);
		this.images.set(name, resource);
		return [];
	}

	/** Collapses white space and puts loose text beside `tspan`s into one of its own. */
	#text(element: Element): void {
		const outer = element.localName === 'text';
		const nodes = Array.from(element.childNodes);
		const spans = nodes.some((node) => node.nodeType === 1);
		for (const [index, node] of nodes.entries()) {
			if (node.nodeType !== 3) continue;
			let value = (node.nodeValue ?? '').replace(/\s+/g, ' ');
			if (outer && !index) value = value.trimStart();
			if (outer && index === nodes.length - 1) value = value.trimEnd();
			const text = this.root.ownerDocument.createTextNode(value);
			if (!value) element.removeChild(node);
			else if (!spans) element.replaceChild(text, node);
			else {
				const span = this.#create('tspan');
				span.appendChild(text);
				element.replaceChild(span, node);
			}
		}
	}
}

/** The drawing of `inline`, parsed and styled, or `undefined` when it cannot be read. */
async function readDrawing(
	inline: EmailDrawingInline,
	context: SvgContext,
): Promise<EmailDrawing | undefined> {
	const xml = context.elements > 0 ? svgXml(inline.markup) : undefined;
	const root = xml ? await context.writer.parseSvgMarkup(xml) : undefined;
	if (!root) return undefined;
	const width = inline.width ?? 300;
	const height = inline.height ?? 150;
	const { parts } = context;
	const masks = /<mask/i.test(inline.markup);
	const exact = masks
		? await parts.load('The reader of masks', () => import('./svg-exact'))
		: undefined;
	const preparation = new Preparation(root, context, width, height, exact);
	preparation.run({
		color: `#${inline.color ?? '000000'}`,
		'font-size': `${(inline.size ?? 12) / 0.75}`,
		...(inline.family && { 'font-family': inline.family }),
		...(inline.bold && { 'font-weight': 'bold' }),
		...(inline.italic && { 'font-style': 'italic' }),
	});
	if (preparation.served) {
		const servers = await parts.load(
			'The painter of patterns and masks',
			() => import('./svg-servers'),
		);
		const { doubtful, incomplete, shares, view } = preparation;
		if (servers) {
			// A rule that is not followed may have given a mask its colours.
			const unsure =
				(masks && !exact) ||
				context.sheet.limited ||
				(context.repainted ??= servers.skippedRulesRepaint(context.sheet.html, STYLES));
			servers.prepareServers(root, context, {
				view,
				width,
				height,
				incomplete,
				doubtful: (element) => unsure || doubtful.has(element),
				shared: (element) => shares.has(element),
			});
		} else plainServers(root, context);
	}
	if (preparation.marked) {
		const markers = await parts.load('The painter of markers', () => import('./svg-markers'));
		if (markers) markers.boundMarkers(root, context);
		else plainMarkers(root, context);
	}
	return { root, images: preparation.images, width };
}

/** The drawings in `blocks`, in document order, at any depth. */
function* drawingInlines(blocks: readonly EmailBlock[]): Generator<EmailDrawingInline> {
	for (const block of blocks) {
		if (block.kind === 'paragraph') {
			for (const inline of block.inlines) if (inline.kind === 'drawing') yield inline;
		} else if (block.kind === 'box') yield* drawingInlines(block.blocks);
		else if (block.kind === 'table')
			for (const row of block.rows)
				for (const cell of row.cells) yield* drawingInlines(cell.blocks);
	}
}

/** Every drawing of a body that can be read, and whether something was left out of one. */
export async function readEmailDrawings(
	blocks: readonly EmailBlock[],
	options: Pick<SvgContext, 'writer' | 'sheet' | 'pictures'> & { parts?: OptionalParts },
): Promise<{ found: Map<EmailInline, EmailDrawing>; simplified: boolean }> {
	const context: SvgContext = {
		...options,
		parts: options.parts ?? new OptionalParts(new Set()),
		elements: MAX_DRAWING_ELEMENTS,
		simplified: false,
		tiled: MAX_TILED_ELEMENTS,
		copied: MAX_COPIED_LENGTH,
	};
	const found = new Map<EmailInline, EmailDrawing>();
	for (const inline of drawingInlines(blocks)) {
		const drawing = await readDrawing(inline, context);
		if (drawing) found.set(inline, drawing);
		else context.simplified = true;
	}
	return { found, simplified: context.simplified };
}
