// An `<svg>` of a mail body ready for the PDF writer, which reads the plain attributes of the
// drawings this library writes. Here the CSS an author relies on is written out: `style` and
// `<style>` rules over presentation attributes, inherited properties on the shapes that use them,
// percentages against the view box and collapsed white space. What the writer cannot draw is
// taken out and reported. The markup is hostile input: sizes, references and nesting are bounded.

import { DRAWING_PRESET_COLORS } from '../drawingml/preset-colors';
import type { PdfImageResource } from '../pdf/write/index';
import { parseDeclarations } from '../text/css-rules';
import { cssColor, cssLength } from './css-values';
import type { EmailBlock, EmailInline } from './html-blocks';
import { sheetDeclarations, type EmailStyleSheet } from './html-style';
import type { PdfWriter } from './pdf-flow';
import { onDemand } from './on-demand';
import { svgXml } from './svg-markup';
import { markupLength, UseExpander } from './svg-use';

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

const INHERITED = (
	'color fill fill-opacity fill-rule stroke stroke-width stroke-opacity stroke-linecap ' +
	'stroke-linejoin stroke-dasharray marker-start marker-end clip-rule visibility font-family ' +
	'font-size font-weight font-style letter-spacing text-anchor'
).split(' ');
const OWN = (
	'opacity display clip-path mask mask-type filter transform stop-color stop-opacity ' +
	'text-decoration dominant-baseline'
).split(' ');
const PROPERTIES = new Set([...INHERITED, ...OWN]);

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
const COLORS = new Set(['fill', 'stroke', 'stop-color', 'color']);
/** Black for a colour that cannot be read. No value a message gives ends with a space. */
const UNREADABLE = '#000000 ';
/** The side of the view box a percentage is of: its width, its height or their mean. */
const PERCENT_OF: readonly [string, 0 | 1 | 2][] = [
	['x', 0],
	['y', 1],
	['width', 0],
	['height', 1],
	['cx', 0],
	['cy', 1],
	['rx', 0],
	['ry', 1],
	['r', 2],
	['x1', 0],
	['y1', 1],
	['x2', 0],
	['y2', 1],
];

type Properties = Record<string, string | undefined>;
/** Width, height and mean side of the view box that percentages are of. */
type Box = readonly [number, number, number];

interface Visit {
	element: Element;
	inherited: Properties;
	/** Inside a clip path or marker. */
	reused: boolean;
	box: Box;
	/** The ids of the `<use>` targets this element is a copy inside of. */
	via?: readonly string[];
}

/** A length in user units (pixels); `em` against `size` pixels. */
const pixels = (value: string, size: number): string => {
	const points = cssLength(value, size * 0.75);
	return points === undefined ? value : `${Math.round((points / 0.75) * 1000) / 1000}`;
};

const viewBox = (width: number, height: number): Box => [
	width,
	height,
	Math.sqrt((width * width + height * height) / 2),
];

/** The size of an element's view box, when it has a valid one. */
function viewSize(element: Element): Box | undefined {
	const view = (element.getAttribute('viewBox') ?? '')
		.trim()
		.split(/[\s,]+/)
		.map(Number);
	const valid = view.length === 4 && view.every(Number.isFinite) && view[2]! > 0 && view[3]! > 0;
	return valid ? viewBox(view[2]!, view[3]!) : undefined;
}

class Preparation {
	readonly images = new Map<string, PdfImageResource>();
	/** Whether a shape is filled with a pattern or seen through a mask (`svg-servers`). */
	served = false;
	/** The `SERVERS` that lost a part, or a colour, that cannot be drawn. */
	readonly incomplete = new Set<Element>();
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
	) {
		this.view = viewSize(root) ?? viewBox(width, height);
		this.#uses = new UseExpander(root, context);
	}

	run(inherited: Properties): void {
		const stack: Visit[] = [{ element: this.root, inherited, reused: false, box: this.view }];
		for (let visit = stack.pop(); visit; visit = stack.pop()) {
			const next = this.#element(visit);
			for (let index = next.length - 1; index >= 0; index--) stack.push(next[index]!);
		}
	}

	#drop(element: Element, report = true): Visit[] {
		if (report) this.#report(element);
		element.parentNode?.removeChild(element);
		return [];
	}

	/** Something in or of `element` is left out: what is drawn through it is drawn without it. */
	#report(element: Element): void {
		this.context.simplified = true;
		for (let up: Node | null = element; up; up = up.parentNode)
			if (SERVERS.has(up.nodeName)) this.incomplete.add(up as Element);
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
		const own = symbol ?? this.#declared(element);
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
		if (name === 'stop' ? own['stop-color'] === UNREADABLE : styled && unreadable(values))
			this.#report(element);
		if (own.mask === 'none') delete own.mask;
		if (own.mask || server) this.served = true;
		for (const property of PROPERTIES) element.removeAttribute(property);
		element.removeAttribute('style');
		for (const property of OWN)
			if (own[property] && property !== 'filter') element.setAttribute(property, own[property]);
		if (styled) this.#inherit(element, values, visit);
		if (name === 'image') return this.#image(element, visit.box);
		if (TEXT.has(name)) this.#text(element);
		const inside = reused || name === 'clipPath' || name === 'marker';
		return this.context.writer.childElements(element).map((child) => ({
			element: child,
			inherited: values,
			reused: inside,
			box: (symbol && viewSize(element)) ?? visit.box,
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
			const length = property === 'stroke-width' || property === 'letter-spacing';
			element.setAttribute(property, length ? pixels(value, size) : value);
		}
		this.#percentages(element, box);
	}

	/** Presentation attributes, then style rules, then the `style` attribute. */
	#declared(element: Element): Properties {
		const attrs = new Map<string, string>();
		for (const name of ['class', 'id']) {
			const value = element.getAttribute(name);
			if (value) attrs.set(name, value);
		}
		const own: Properties = {};
		const take = (property: string, raw: string) => {
			const value = raw.trim();
			if (!PROPERTIES.has(property) || !value || /^inherit$/i.test(value)) return;
			own[property] = COLORS.has(property) ? this.#paint(value) : value;
		};
		for (const property of PROPERTIES) take(property, element.getAttribute(property) ?? '');
		const like = { name: element.localName.toLowerCase(), attrs, children: [] };
		for (const [property, value] of sheetDeclarations(this.context.sheet, like))
			take(property, value);
		const inline = parseDeclarations(element.getAttribute('style') ?? undefined);
		for (const [property, value] of inline)
			take(property, value.replace(/(?<!\s)\s*!important\s*$/i, ''));
		return own;
	}

	/** A colour the writer reads: one that cannot be read is drawn black and reported. */
	#paint(value: string): string {
		// The colour after a reference is for one that cannot be followed.
		const reference = /^url\([^)]{0,512}\)/i.exec(value);
		if (reference) return reference[0];
		if (/^(?:none|currentcolor)$/i.test(value)) return value;
		try {
			const color = this.context.writer.parseColor(value);
			if (!color || Object.values(color).every(Number.isFinite)) return value;
		} catch {
			const color = cssColor(value);
			if (color) return `#${color}`;
			const name = value.toLowerCase();
			if (Object.hasOwn(DRAWING_PRESET_COLORS, name)) return DRAWING_PRESET_COLORS[name]!;
		}
		this.context.simplified = true;
		return UNREADABLE;
	}

	#percentages(element: Element, box: Box): void {
		for (const [name, side] of PERCENT_OF) {
			const value = element.getAttribute(name);
			const percent = value && /^\s*(-?\d+(?:\.\d+)?)%\s*$/.exec(value);
			if (percent) element.setAttribute(name, `${(box[side] * Number(percent[1])) / 100}`);
		}
	}

	/** A link draws what it holds. */
	#link(visit: Visit): Visit[] {
		const { element } = visit;
		const parent = element.parentNode;
		if (!parent) return [];
		const group = this.#create(TEXT.has(parent.nodeName) ? 'tspan' : 'g');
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
			this.#symbols.set(view, { ...this.#declared(symbol), display: undefined });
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

	#image(element: Element, box: Box): Visit[] {
		this.#percentages(element, box);
		const src = element.getAttribute('href') ?? '';
		// A picture on the web is reported by the resolver, never fetched.
		const resource = /^(?:cid|data|https?):/i.test(src)
			? this.context.pictures.resolve(src)
			: undefined;
		if (!resource) return this.#drop(element);
		// A short name, so the writer does not compare megabytes of data.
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

/** Whether what is drawn with `values` has a colour that cannot be read. */
const unreadable = (values: Properties) =>
	['fill', 'stroke'].some((paint) => {
		const value = /^currentcolor$/i.test(values[paint] ?? '') ? values.color : values[paint];
		return value === UNREADABLE;
	});

/** A `font-size` in pixels against the parent's. */
function fontSize(value: string, size: number): string {
	const percent = /^(\d{1,6}(?:\.\d{1,6})?)%$/.exec(value);
	return percent ? `${(size * Number(percent[1])) / 100}` : pixels(value, size);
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
	const preparation = new Preparation(root, context, width, inline.height ?? 150);
	preparation.run({
		color: `#${inline.color ?? '000000'}`,
		'font-size': `${(inline.size ?? 12) / 0.75}`,
		...(inline.family && { 'font-family': inline.family }),
		...(inline.bold && { 'font-weight': 'bold' }),
		...(inline.italic && { 'font-style': 'italic' }),
	});
	if (preparation.served) {
		const { prepareServers } = await onDemand(
			import('./svg-servers'),
			'The patterns and masks of a drawing',
		);
		prepareServers(root, context, preparation.view, preparation.incomplete);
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
	options: Pick<SvgContext, 'writer' | 'sheet' | 'pictures'>,
): Promise<{ found: Map<EmailInline, EmailDrawing>; simplified: boolean }> {
	const context: SvgContext = {
		...options,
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
