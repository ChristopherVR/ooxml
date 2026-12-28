import { resolvePdfTextFont, type PdfFontSet, type PdfImageResource } from 'ooxml-core/pdf/write';
import { decodePdfImage } from '../export/pdf-image';
import { drawingFontFamily } from './font-stack';
import { FILTER_UNITS, setAttributes } from './render-effects';

const XLINK = 'http://www.w3.org/1999/xlink';
/** The most effects of a page that are painted by the browser, and the longest side of one. */
const MAX_PICTURES = 200;
const MAX_SIDE = 1024;
/** What the parts of all their pictures may take to write down, in characters. */
const MAX_SOURCE = 100_000_000;
/** Pixels to a deviation of the blur, as in the PDF writer. */
const DETAIL = 3;
/** The least pixels to an inch where a pattern shows, which has more detail than its soft edges. */
const PATTERN_DETAIL = 200;
const BLURRED =
	'[data-glow],[data-shadow][filter],[data-inner],[data-recolor],[data-reflection]>[filter],[data-soft-edges]';
const FACES = [
	['Times', '"Times New Roman","Liberation Serif",Times,serif'],
	['Courier', '"Courier New","Liberation Mono",Courier,monospace'],
	['Helvetica', 'Arial,"Liberation Sans",Helvetica,sans-serif'],
] as const;

/** What the nodes of a page refer to. */
class Shown {
	readonly #ids: Map<string, Element>;
	constructor(svg: Element) {
		this.#ids = new Map(Array.from(svg.querySelectorAll('[id]'), (node) => [node.id, node]));
	}
	/** All that `node` refers to, directly or through that, each once. */
	references(node: Element): Set<Element> {
		const found = new Set<Element>();
		const open = [node];
		for (let next = open.pop(); next; next = open.pop())
			for (const inner of [next, ...next.querySelectorAll('*')])
				for (const { value } of inner.attributes) {
					const id = /^(?:url\()?#([^)]+)\)?$/.exec(value)?.[1];
					const target = id && this.#ids.get(id);
					if (!target || found.has(target) || node.contains(target)) continue;
					found.add(target);
					open.push(target);
				}
		const inside = ({ parentElement: outer }: Element): boolean =>
			!!outer && (found.has(outer) || inside(outer));
		return new Set([...found].filter((target) => !inside(target)));
	}
	get(value: string | null): Element | undefined {
		return this.#ids.get(/^url\(#(.+)\)$/.exec(value ?? '')?.[1] ?? '');
	}
}

/** Whether the writer cannot blur this from outlines alone. */
function needsPicture(node: Element, parts: readonly Element[], letters = 'text,'): boolean {
	const has = (selector: string) =>
		parts.some((part) => (part !== node && part.matches(selector)) || part.querySelector(selector));
	// The repeats of a pattern are clipped to its shape, and the writer softens outlines only.
	if (node.matches('[data-soft-edges]')) return has('[clip-path]');
	if (node.matches('[data-glow]')) return has(`${letters}[data-frame],[clip-path]`);
	if (node.matches('[data-inner]')) return true;
	if (node.matches('[data-recolor]')) return has('image');
	// The tile of a hatch is an image as well.
	return has(
		node.matches('[data-shadow]')
			? `${letters}image,[filter],[mask]`
			: `${letters}image,[filter],[mask],[clip-path],[fill^="url(#visio-pattern"]`,
	);
}

/** The text of a copy in the faces of the standard fonts, or false when a supplied font has it. */
function standardText(node: Element, fonts: PdfFontSet): boolean {
	for (const text of node.querySelectorAll('[font-family]')) {
		const family = drawingFontFamily(text.getAttribute('font-family')!);
		const font = resolvePdfTextFont(text.textContent ?? '', family, false, false, fonts);
		if (font?.kind === 'embedded') return false;
		const face = FACES.find(([name]) => font?.baseFont.startsWith(name));
		if (face) text.setAttribute('font-family', face[1]);
	}
	return true;
}

/**
 * The PDF writer blurs outlines. What it has none of (pictures, letters of a standard font, what a
 * reflection fades) the browser paints here instead, at the detail a blur of that width has, and the
 * page gets the picture in place of the effect. Past the limits, without a canvas, or when a browser
 * paints nothing the writer makes do; returns whether it has to.
 */
export async function bakeEffects(
	doc: Document,
	svg: Element,
	images: Map<string, PdfImageResource>,
	fonts: PdfFontSet,
): Promise<boolean> {
	const effects = [...svg.querySelectorAll(BLURRED)];
	if (!effects.length) return false;
	const canvas = !!doc.createElement('canvas').getContext?.('2d');
	let left = false;
	const shown = new Shown(svg);
	const pictures = new Map<Element, Element>();
	// In the document of the page, which loads nothing.
	const make = (name: string) =>
		svg.ownerDocument.createElementNS('http://www.w3.org/2000/svg', name);
	const inPicture = (node: Element): boolean =>
		!!node.parentElement && (pictures.has(node.parentElement) || inPicture(node.parentElement));
	let source = 0;
	for (const node of effects) {
		const filter = shown.get(node.getAttribute('filter'));
		if (!filter || inPicture(node)) continue;
		const used = shown.references(node);
		const parts = [node, ...used];
		if (!needsPicture(node, parts)) continue;
		if (!canvas || pictures.size >= MAX_PICTURES || source > MAX_SOURCE) {
			left = true;
			break;
		}
		const side = (name: string) => Number(filter.getAttribute(name));
		const place = { x: side('x'), y: side('y'), width: side('width'), height: side('height') };
		const blur = Number(filter.querySelector('feGaussianBlur')?.getAttribute('stdDeviation'));
		const sharp = FILTER_UNITS / PATTERN_DETAIL;
		const detail = node.matches('[data-soft-edges],[data-inner],[data-recolor]')
			? Math.min(blur ? blur / DETAIL : sharp, sharp)
			: blur / DETAIL;
		const pixel = Math.max(detail, Math.max(place.width, place.height) / MAX_SIDE);
		if (!(pixel > 0 && place.width > 0 && place.height > 0)) continue;
		const part = make('svg');
		setAttributes(part, {
			width: Math.ceil(place.width / pixel),
			height: Math.ceil(place.height / pixel),
			viewBox: Object.values(place).join(' '),
			preserveAspectRatio: 'none',
			style: 'font-kerning:none',
		});
		const defs = make('defs');
		defs.append(...[...used].map((target) => target.cloneNode(true)));
		const copy = node.cloneNode(true) as Element;
		copy.removeAttribute('transform');
		part.append(defs, copy);
		if (!standardText(part, fonts)) {
			// The writer has the outlines of a supplied font, and only of that.
			left ||= needsPicture(node, parts, '');
			continue;
		}
		const text = new XMLSerializer().serializeToString(part);
		source += text.length;
		let seen = false;
		const image = await decodePdfImage(
			doc,
			`data:image/svg+xml;charset=utf-8,${encodeURIComponent(text)}`,
			undefined,
			(rgba) => (seen = rgba.some((value, at) => at % 4 === 3 && value > 0)),
		);
		if (!image || !seen) {
			left = true;
			continue;
		}
		const href = `visio-effect:${pictures.size}`;
		images.set(href, image);
		const picture = make('image');
		setAttributes(picture, { ...place, preserveAspectRatio: 'none' });
		picture.setAttributeNS(XLINK, 'xlink:href', href);
		const group = make('g');
		group.setAttribute('aria-hidden', 'true');
		const transform = node.getAttribute('transform');
		if (transform) group.setAttribute('transform', transform);
		group.append(picture);
		pictures.set(node, group);
	}
	for (const [node, picture] of pictures) node.replaceWith(picture);
	// What is gone from the page but still shown by another part of it.
	const kept = make('defs');
	kept.append(...shown.references(svg));
	if (kept.hasChildNodes()) svg.append(kept);
	return left;
}
