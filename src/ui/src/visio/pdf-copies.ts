import { visioArrowPlacement } from 'ooxml-core/visio';
import { setAttributes, wideStroke } from './render-effects';
import { matrix, svgElement } from './render-svg';

/** Text is widened by copies around it; a glow around more text than this keeps it narrow. */
const MAX_WIDE_TEXT = 64;
const PAINT =
	'opacity filter clip-path fill-opacity stroke-opacity stroke-dasharray marker-start marker-end';

const amount = (element: Element, name: string, fallback = 0) => {
	const value = Number.parseFloat(element.getAttribute(name) ?? '');
	return Number.isFinite(value) ? value : fallback;
};
const paints = (element: Element, name: 'fill' | 'stroke', fallback: string) =>
	(element.getAttribute(name) ?? fallback) !== 'none' &&
	amount(element, `${name}-opacity`, 1) > 0.001;

/** The writer ends open lines flat: a dot on both ends of each outline makes them round. */
function roundEnds(path: Element): void {
	const d = path.getAttribute('d') ?? '';
	const round = d.replace(/M[^MZ]*(?=M|$)/g, (part) => {
		const values = part.match(/-?[\d.]+(?:e[-+]?\d+)?/gi) ?? [];
		return `${part} M ${values.slice(0, 2).join(' ')} Z M ${values.slice(-2).join(' ')} Z `;
	});
	path.setAttribute('d', round);
}

/**
 * The page SVG repeats a group for its glow, and any shape for its reflection, by reference
 * (`render-copies.ts`, which also bounds the copies). The PDF writer reads neither references nor the
 * filter that widens a silhouette, so this writes the copies out: a reflection as it is, a glow as
 * outlines of one colour that are as wide as the glow, which the writer blurs. A page without either
 * is returned as it is.
 */
export function withCopies(svg: Element): Element {
	if (!svg.querySelector('[data-glow],[data-reflection]')) return svg;
	const page = svg.cloneNode(true) as Element;
	const ids = new Map([...page.querySelectorAll('[id]')].map((node) => [node.id, node]));
	const find = (element: Element, name: string) =>
		ids.get(element.getAttribute(name)?.slice(5, -1) ?? '');
	// A copy lies before what it repeats, so from the last one on each source is already complete.
	for (const use of [...page.querySelectorAll('use')].reverse()) {
		const id = use.getAttributeNS('http://www.w3.org/1999/xlink', 'href')?.slice(1) ?? '';
		if (id.startsWith('visio-drawn-')) use.replaceWith(ids.get(id)!.cloneNode(true));
	}
	// The outermost glow comes first and takes in those inside it.
	for (const halo of page.querySelectorAll('g[filter]')) {
		const filter = find(halo, 'filter');
		const spread = filter && amount(filter, 'data-spread');
		if (filter && spread) {
			const wide = halo.querySelectorAll('text').length <= MAX_WIDE_TEXT;
			const color = filter.querySelector('feFlood')!.getAttribute('flood-color')!;
			for (const child of [...halo.children]) widen(child, color, spread, wide);
			// The glow of one shape has its width already.
		} else if (halo.hasAttribute('data-glow'))
			halo.querySelectorAll('[stroke-linecap="round"]').forEach(roundEnds);
	}
	for (const filter of page.querySelectorAll('filter[data-spread]'))
		filter.replaceChildren(filter.querySelector('feGaussianBlur')!);
	return page;

	/** Turns a copy into the silhouette that glows: every part in one colour and `spread` wider. */
	function widen(element: Element, color: string, spread: number, wideText: boolean): void {
		const name = element.localName;
		// The writer lets a fading copy (a reflection) cast nothing.
		if (/^(title|desc|defs|clipPath|mask)$/.test(name) || element.hasAttribute('mask'))
			return element.remove();
		// Faint paint counts in full; soft edges only take it away.
		const filter = find(element, 'filter');
		const blur = filter?.querySelector('feGaussianBlur');
		if (blur && !filter!.querySelector('[operator="erode"]'))
			spread += amount(filter!, 'data-spread') + amount(blur, 'stdDeviation') * 2.5;
		if (/^(image|use)$/.test(name)) {
			// A picture counts with its whole box.
			const box = svgElement('rect');
			for (const side of ['x', 'y', 'width', 'height', 'transform'])
				if (element.hasAttribute(side)) box.setAttribute(side, element.getAttribute(side)!);
			element.replaceWith(box);
			return widen(box, color, spread, wideText);
		}
		// A cropped picture covers the outline that holds it.
		const clip = element.querySelector('image,use') && find(element, 'clip-path');
		if (clip?.childElementCount === 1)
			element.replaceChildren(clip.firstElementChild!.cloneNode(true));
		const fill = name !== 'line' && paints(element, 'fill', '#000');
		const stroke = paints(element, 'stroke', 'none');
		// The writer reads no markers in a silhouette: an arrowhead becomes a path of its own.
		const heads: Element[] = [];
		for (const side of ['start', 'end'] as const) {
			const marker = find(element, `marker-${side}`);
			const place =
				marker &&
				visioArrowPlacement(element.getAttribute('d') ?? '', side, -amount(marker, 'refX'));
			if (!place) continue;
			const head = marker.querySelector('path')!.cloneNode(true) as Element;
			head.setAttribute('transform', matrix(place));
			heads.push(head);
		}
		element.after(...heads);
		for (const attribute of PAINT.split(' ')) element.removeAttribute(attribute);
		if (/^(g|svg|text|tspan)$/.test(name)) {
			if (name.startsWith('t')) element.setAttribute('fill', color);
			for (const child of [...element.children]) widen(child, color, spread, wideText);
			if (name === 'text' && wideText)
				for (let turn = 0; turn < 8; turn++) {
					const angle = (turn * Math.PI) / 4;
					const [x, y] = [Math.cos(angle) * spread, Math.sin(angle) * spread];
					const moved = svgElement('g');
					moved.setAttribute('transform', `translate(${x} ${y})`);
					moved.append(element.cloneNode(true));
					element.after(moved);
				}
		} else if (fill || stroke) {
			const width = stroke ? amount(element, 'stroke-width', 1) : 0;
			setAttributes(element, {
				fill: fill ? color : 'none',
				...wideStroke(color, width, spread),
			});
			if (name === 'path') roundEnds(element);
		} else element.remove();
		for (const head of heads) widen(head, color, spread, wideText);
	}
}
