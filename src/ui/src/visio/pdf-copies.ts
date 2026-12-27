import { dashedPath } from 'ooxml-core/visio/ui';
import { append, setAttributes, wideStroke } from './render-effects';

/** Text in a standard font is widened by copies around it; more of it than this stays narrow. */
const MAX_WIDE_TEXT = 64;

const amount = (element: Element, name: string) => Number(element.getAttribute(name)) || 0;

/** The writer blurs whole lines with flat ends: this cuts the dashes and puts a dot on every end. */
function plainLine(path: Element): void {
	const dash = path.getAttribute('stroke-dasharray')?.split(' ').map(Number);
	path.removeAttribute('stroke-dasharray');
	const d = path.getAttribute('d') ?? '';
	const line = (dash && path.getAttribute('fill') === 'none' && dashedPath(d, dash)) || d;
	const round = line.replace(/M[^MZ]*(?=M|$)/g, (part) => {
		const values = part.match(/-?[\d.]+(?:e[-+]?\d+)?/gi) ?? [];
		return `${part} M ${values.slice(0, 2).join(' ')} Z M ${values.slice(-2).join(' ')} Z `;
	});
	path.setAttribute('d', round);
}

/**
 * The page SVG shows what was drawn again by reference, for reflections and for text and pictures
 * in the glow of a group (`render-copies.ts`, which also bounds that). The PDF writer reads no
 * references, so this writes the copies out: a reflection as it is, a glow as outlines of its colour,
 * which the writer blurs. A page without either is returned as it is.
 */
export function withCopies(svg: Element): Element {
	if (!svg.querySelector('[data-glow],[data-reflection]')) return svg;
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
	for (const halo of page.querySelectorAll('[data-glow]')) {
		const filter = ids.get(halo.getAttribute('filter')!.slice(5, -1))!;
		const color = filter.querySelector('feFlood')?.getAttribute('flood-color');
		halo.querySelectorAll('path').forEach(plainLine);
		// The glow of one shape has its colour already.
		if (!color) continue;
		for (const node of halo.querySelectorAll('path,rect,text,tspan')) {
			node.removeAttribute('fill-opacity');
			for (const name of ['fill', 'stroke'])
				if ((node.getAttribute(name) ?? 'none') !== 'none') node.setAttribute(name, color);
		}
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
