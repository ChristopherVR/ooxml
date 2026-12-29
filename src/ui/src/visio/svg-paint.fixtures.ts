import type { VisioMatrix } from 'ooxml-core/visio';
import {
	composeVisioTransform,
	invertVisioTransform,
	readVisioTransform,
	VISIO_IDENTITY_TRANSFORM,
} from 'ooxml-core/visio/ui';
import { decodePng } from '../../../core/drawingml/raster-decode';
import { covers } from './svg-coverage.fixtures';

type Rgb = [number, number, number];
const pictures = new Map<string, ReturnType<typeof decodePng>>();
const decoded = (href: string) => {
	if (!pictures.has(href)) {
		const bytes = Uint8Array.from(atob(href.split(',')[1]!), (c) => c.charCodeAt(0));
		pictures.set(href, decodePng(bytes));
	}
	return pictures.get(href);
};
const hex = (value: string): Rgb =>
	[1, 3, 5].map((at) => parseInt(value.slice(at, at + 2), 16)) as Rgb;

/** From the coordinates of a drawn element to those of `within`. */
export function placedIn(within: Element, element: Element): VisioMatrix {
	let world: VisioMatrix = VISIO_IDENTITY_TRANSFORM;
	for (let node = element; node !== within; node = node.parentElement!)
		world = composeVisioTransform(readVisioTransform(node.getAttribute('transform')), world);
	return world;
}
const moved = ([a, b, c, d, e, f]: VisioMatrix, x: number, y: number) =>
	[a * x + c * y + e, b * x + d * y + f] as const;

/** The color a flat paint or a linear gradient over places of the drawing has there. */
function paintAt(svg: Element, paint: string, x: number, y: number): Rgb | undefined {
	if (!paint.startsWith('url(')) return /^#[\da-f]{6}$/i.test(paint) ? hex(paint) : undefined;
	const gradient = svg.closest('svg')!.querySelector(paint.slice(4, -1))!;
	const [x1, y1, x2, y2] = ['x1', 'y1', 'x2', 'y2'].map((name) =>
		Number(gradient.getAttribute(name)),
	) as [number, number, number, number];
	const [dx, dy] = [x2 - x1, y2 - y1];
	const at = ((x - x1) * dx + (y - y1) * dy) / (dx * dx + dy * dy);
	const [from, to] = [...gradient.querySelectorAll('stop')].map((stop) =>
		hex(stop.getAttribute('stop-color')!),
	) as [Rgb, Rgb];
	return from.map((v, i) => v + (to[i]! - v) * Math.max(0, Math.min(1, at))) as Rgb;
}

/**
 * The color that the paths and pictures in `group` give a white page at a place of `svg`'s own
 * coordinates, drawn over each other without the soft edges of a browser and without a glow.
 */
export function paintedAt(svg: Element, group: Element, x: number, y: number): Rgb {
	let color: Rgb = [255, 255, 255];
	const over = (paint: ArrayLike<number>, opacity: number) => {
		color = color.map((v, i) => v + (paint[i]! - v) * opacity) as Rgb;
	};
	for (const node of group.querySelectorAll('path, image')) {
		if (
			node.closest(
				'defs, [data-glow], [opacity="0"], [data-geometry="mark"], [visibility="hidden"]',
			)
		)
			continue;
		const inverse = invertVisioTransform(placedIn(svg, node));
		if (!inverse) continue;
		const [px, py] = moved(inverse, x, y);
		const clip = node.localName === 'path' && node.getAttribute('clip-path');
		if (clip) {
			const area = node.ownerDocument.createElementNS(node.namespaceURI, 'path');
			area.setAttribute(
				'd',
				svg.closest('svg')!.querySelector(clip.slice(4, -1))!.firstElementChild!.getAttribute('d')!,
			);
			area.setAttribute('fill', '#000');
			area.setAttribute('fill-rule', 'evenodd');
			if (!covers(area, px, py)) continue;
		}
		const number = (name: string) => Number(node.getAttribute(name) ?? 0);
		if (node.localName === 'image') {
			const picture = decoded(node.getAttribute('href')!)!;
			const column = Math.floor((px / number('width')) * picture.width);
			const row = Math.floor((py / number('height')) * picture.height);
			if (column < 0 || row < 0 || column >= picture.width || row >= picture.height) continue;
			const at = row * picture.width + column;
			over(picture.rgb.subarray(3 * at, 3 * at + 3), picture.alpha ? picture.alpha[at]! / 255 : 1);
			continue;
		}
		const [fill, stroke] = ['fill', 'stroke'].map((name) => node.getAttribute(name) ?? 'none');
		const bare = node.cloneNode() as Element;
		bare.setAttribute('stroke', 'none');
		if (fill !== 'none' && covers(bare, px, py)) {
			const paint = paintAt(svg, fill!, px, py);
			if (paint) over(paint, Number(node.getAttribute('fill-opacity') ?? 1));
		}
		bare.setAttribute('stroke', stroke!);
		bare.setAttribute('fill', 'none');
		if (stroke !== 'none' && covers(bare, px, py)) {
			const paint = paintAt(svg, stroke!, px, py);
			if (paint) over(paint, Number(node.getAttribute('stroke-opacity') ?? 1));
		}
	}
	return color;
}
