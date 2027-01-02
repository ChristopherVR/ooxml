// What the elements of a mail body's drawing cover, for the units of its patterns and masks.

import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../geometry/affine';
import { transformAffinePoint } from '../geometry/affine-point';
import type { PdfWriter } from './pdf-flow';

/** x, y, width and height. */
export type Bounds = [number, number, number, number];

/** Of what draws nothing: it does not widen the group it is in. */
const NOTHING: Bounds = [0, 0, 0, 0];

/** Measures each element once. Strokes do not count; a drawing's depth is bounded when it is read. */
export class SvgBounds {
	readonly #bounds = new Map<Element, Bounds | undefined>();
	constructor(readonly writer: PdfWriter) {}

	/** A `transform` as one map; `undefined` when it cannot be read. */
	matrix(transform: string | null): AffineMatrix | undefined {
		try {
			return this.writer
				.parseTransform(transform)
				.reduce<AffineMatrix>(composeAffine, IDENTITY_AFFINE);
		} catch {
			return undefined;
		}
	}

	/** What an element covers in its own space; `undefined` when it holds text. */
	of(element: Element): Bounds | undefined {
		if (!this.#bounds.has(element)) this.#bounds.set(element, this.#measure(element));
		return this.#bounds.get(element);
	}

	#measure(element: Element): Bounds | undefined {
		const { writer } = this;
		const name = element.localName;
		if (name === 'text' || name === 'tspan') return undefined;
		const side = (attribute: string) => writer.number(element.getAttribute(attribute));
		if (name === 'image' || (name === 'svg' && side('width') > 0 && side('height') > 0))
			return [side('x'), side('y'), side('width'), side('height')];
		if (name !== 'g' && name !== 'svg') {
			const data = name === 'path' ? element.getAttribute('d') : writer.basicShapePath(element);
			return writer.pathBounds(writer.parsePath(data ?? '') ?? []) ?? NOTHING;
		}
		let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity];
		for (const child of writer.childElements(element)) {
			if (/^(?:defs|clipPath|marker|mask|pattern|\w+Gradient)$/.test(child.localName)) continue;
			const box = this.of(child);
			if (box === NOTHING) continue;
			const matrix = this.matrix(child.getAttribute('transform'));
			if (!box || !matrix) return undefined;
			for (const [x, y] of [
				[box[0], box[1]],
				[box[0] + box[2], box[1]],
				[box[0], box[1] + box[3]],
				[box[0] + box[2], box[1] + box[3]],
			] as const) {
				const point = transformAffinePoint(matrix, x, y);
				left = Math.min(left, point.x);
				right = Math.max(right, point.x);
				top = Math.min(top, point.y);
				bottom = Math.max(bottom, point.y);
			}
		}
		return left <= right ? [left, top, right - left, bottom - top] : NOTHING;
	}
}

const LENGTH = /^([+-]?(?:\d{1,9}(?:\.\d{0,12})?|\.\d{1,12})(?:e[+-]?\d{1,2})?)(%|px)?$/i;

/**
 * The area of a pattern or mask in user space: shares of `box`, or without one lengths and
 * percentages of `view`. `otherwise` has the sides it does not give.
 */
export function serverArea(
	server: Element,
	box: Bounds | undefined,
	view: readonly number[],
	otherwise: readonly string[],
): Bounds | undefined {
	const area = ['x', 'y', 'width', 'height'].map((name, index) => {
		const match = LENGTH.exec((server.getAttribute(name) ?? otherwise[index]!).trim());
		if (!match) return NaN;
		const number = Number(match[1]) / (match[2] === '%' ? 100 : 1);
		const side = index % 2;
		if (box) return number * box[2 + side]! + (index < 2 ? box[side]! : 0);
		return match[2] === '%' ? number * view[side]! : number;
	});
	return area.every(Number.isFinite) ? (area as Bounds) : undefined;
}

/**
 * The tiles a viewer goes through to paint `box` with tiles of `width` by `height` set by `matrix`:
 * those of the rectangle around the box in the space of the tiles, which a skew makes long.
 */
export function tilesOver(
	[, , across, down]: Bounds,
	[a, b, c, d]: AffineMatrix,
	width: number,
	height: number,
): number {
	const scale = Math.abs(a * d - b * c);
	const columns = (Math.abs(d) * across + Math.abs(c) * down) / (scale * width) + 1;
	const rows = (Math.abs(b) * across + Math.abs(a) * down) / (scale * height) + 1;
	return columns * rows;
}
