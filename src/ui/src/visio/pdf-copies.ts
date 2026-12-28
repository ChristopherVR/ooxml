import type { VisioMatrix } from 'ooxml-core/visio';
import {
	composeVisioTransform,
	invertVisioTransform,
	moveVisioBox,
	readVisioTransform,
	visioSolids,
	VISIO_IDENTITY_TRANSFORM,
} from 'ooxml-core/visio/ui';
import { append, setAttributes, wideStroke } from './render-effects';

/** Text in a standard font is widened by copies around it; more of it than this stays narrow. */
const MAX_WIDE_TEXT = 64;

const amount = (element: Element, name: string) => Number(element.getAttribute(name)) || 0;

/** Lines whose dashes the writer would not see in what it blurs. */
export const BLURRED_DASHES = '[filter] path[stroke-dasharray],path[filter][stroke-dasharray]';

/** Cuts a line into its dashes, apart from the fill and the arrowheads of the path. */
function cutDashes(path: Element): void {
	const d = visioSolids()?.dashedLine(path);
	if (d === undefined) return;
	const line = path.cloneNode() as Element;
	setAttributes(line, { d, fill: 'none' });
	for (const name of ['stroke-dasharray', 'stroke-dashoffset', 'marker-start', 'marker-end', 'id'])
		line.removeAttribute(name);
	path.setAttribute('stroke', 'none');
	path.removeAttribute('stroke-dasharray');
	path.after(line);
	if (!path.hasAttribute('filter')) return;
	// Both parts are blurred together.
	const whole = line.ownerDocument.createElementNS(line.namespaceURI, 'g');
	path.before(whole);
	for (const name of ['filter', 'transform']) {
		const value = path.getAttribute(name);
		if (value) whole.setAttribute(name, value);
		for (const part of [path, line]) part.removeAttribute(name);
	}
	whole.append(path, line);
}

/**
 * The shadows whose parts lie over each other, and which can be seen through. SVG makes a shadow clear
 * as a whole; the writer makes each part so, and the parts would show in each other. It puts the
 * outlines under a blur together itself, but not letters.
 */
const unevenShadows = (svg: Element): Element[] =>
	[...svg.querySelectorAll('[data-shadow][opacity]')].filter(
		(shadow) =>
			amount(shadow, 'opacity') < 1 &&
			shadow.querySelectorAll('path,rect,text,use,image').length > 1 &&
			(!shadow.hasAttribute('filter') || shadow.querySelector('text,use')),
	);

/** Makes a shadow clear with an even mask over the whole page, which the writer has a group for. */
function evenShadow(shadow: Element, page: Element, id: string): void {
	let world: VisioMatrix = VISIO_IDENTITY_TRANSFORM;
	for (let node = shadow.parentElement; node && node !== page; node = node.parentElement)
		world = composeVisioTransform(readVisioTransform(node.getAttribute('transform')), world);
	const back = invertVisioTransform(world);
	const [, , across, down] = page.getAttribute('viewBox')!.split(' ').map(Number);
	if (!back) return;
	const [x, y, right, top] = moveVisioBox([0, 0, across!, down!], back);
	const area = { x, y, width: right - x, height: top - y };
	const units = 'userSpaceOnUse';
	const defs = page.querySelector('defs')!;
	const paint = append(defs, 'linearGradient', { id: `${id}-paint`, gradientUnits: units, x2: 1 });
	for (const offset of [0, 1])
		append(paint, 'stop', {
			offset,
			'stop-color': '#ffffff',
			'stop-opacity': amount(shadow, 'opacity'),
		});
	const mask = append(defs, 'mask', { id, maskUnits: units, maskContentUnits: units, ...area });
	append(mask, 'rect', { ...area, fill: `url(#${id}-paint)` });
	const whole = append(shadow.parentElement!, 'g', { mask: `url(#${id})` });
	shadow.before(whole);
	whole.append(shadow);
	shadow.removeAttribute('opacity');
}

/**
 * The page SVG shows what was drawn again by reference, for reflections and for text and pictures
 * in a shadow or the glow of a group (`render-copies.ts`, which also bounds that). The PDF writer reads no
 * references, so this writes the copies out: a reflection as it is, a glow as outlines of its colour,
 * which the writer blurs. A page without either is returned as it is.
 */
export function withCopies(svg: Element): Element {
	if (
		!svg.querySelector(
			'[data-glow],[data-reflection],[data-cast],[data-inner],[data-converging],' + BLURRED_DASHES,
		) &&
		!unevenShadows(svg).length
	)
		return svg;
	const page = svg.cloneNode(true) as Element;
	const ids = new Map([...page.querySelectorAll('[id]')].map((node) => [node.id, node]));
	// The writer covers the box of a picture and has no clips in a silhouette.
	for (const picture of page.querySelectorAll('[data-glow] [data-frame]')) {
		const path = append(picture, 'path', { d: picture.getAttribute('data-frame')!, fill: '#000' });
		setAttributes(path, wideStroke('#000', amount(picture, 'stroke-width'), 0));
		picture.replaceChildren(path);
	}
	for (const part of page.querySelectorAll('[data-glow] g[clip-path]')) part.remove();
	// A copy lies before what it repeats, so from the last one on each source is already complete.
	for (const use of [...page.querySelectorAll('use')].reverse()) {
		const id = use.getAttributeNS('http://www.w3.org/1999/xlink', 'href')?.slice(1) ?? '';
		if (/^visio-(drawn|outline)-/.test(id)) use.replaceWith(ids.get(id)!.cloneNode(true));
	}
	for (const path of page.querySelectorAll(BLURRED_DASHES)) cutDashes(path);
	const filterOf = (node: Element) => ids.get(node.getAttribute('filter')!.slice(5, -1))!;
	const colorOf = (node: Element) =>
		filterOf(node).querySelector('feFlood')?.getAttribute('flood-color');
	const recolor = (node: Element, color: string) => {
		for (const part of node.querySelectorAll('path,rect,text,tspan'))
			for (const name of ['fill', 'stroke'])
				if ((part.getAttribute(name) ?? 'none') !== 'none') part.setAttribute(name, color);
	};
	// Without a browser to paint it there is no inner shadow.
	for (const inner of page.querySelectorAll('[data-inner]')) inner.remove();
	// Texts and vectors in a shadow, whose filter gives them its colour on the page.
	for (const cast of page.querySelectorAll('[data-recolor],[data-shadow][filter]')) {
		const color = colorOf(cast);
		if (!color) continue;
		recolor(cast, color);
		// Pictures that could not be painted beforehand: the writer has no colour for them.
		for (const picture of cast.querySelectorAll('image')) picture.remove();
		const blur = filterOf(cast).querySelector('feGaussianBlur');
		if (blur) filterOf(cast).replaceChildren(blur);
		else cast.removeAttribute('filter');
	}
	for (const [index, shadow] of unevenShadows(page).entries())
		evenShadow(shadow, page, `visio-even-${index}`);
	for (const halo of page.querySelectorAll('[data-glow]')) {
		const color = colorOf(halo);
		// The glow of one shape has its colour already.
		if (!color) continue;
		for (const node of halo.querySelectorAll('path,rect,text,tspan'))
			node.removeAttribute('fill-opacity');
		recolor(halo, color);
		const texts = halo.querySelectorAll('text');
		for (const text of texts) {
			const width = amount(text.parentElement!, 'stroke-width');
			const reach = width / 2;
			if (texts.length <= MAX_WIDE_TEXT)
				for (let turn = 0; turn < 8; turn++) {
					const [x, y] = [Math.cos((turn * Math.PI) / 4), Math.sin((turn * Math.PI) / 4)];
					append(text.parentElement!, 'g', {
						transform: `translate(${x * reach} ${y * reach})`,
					}).append(text.cloneNode(true));
				}
			// Letters of a supplied font are widened by a line around their outlines.
			setAttributes(text, { 'data-letters': '', stroke: color, 'stroke-width': width });
		}
	}
	for (const filter of page.querySelectorAll('filter[id^="visio-group-glow-"]'))
		filter.replaceChildren(filter.querySelector('feGaussianBlur')!);
	return page;
}
