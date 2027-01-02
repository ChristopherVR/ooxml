// What the elements of a mail body's drawing cover, for the units of its patterns and masks.

import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../geometry/affine';
import { transformAffinePoint } from '../geometry/affine-point';
import type { PathSegment } from '../geometry/index';
import type { PdfWriter } from './pdf-flow';

/** x, y, width and height. */
export type Bounds = [number, number, number, number];

/** Of what draws nothing: it does not widen the group it is in. */
const NOTHING: Bounds = [0, 0, 0, 0];

/** What one coordinate of a curve reaches from `a` to `d`. */
function reach(a: number, b: number, c: number, d: number): number[] {
	const found = [a, d];
	// Where its slope, a parabola, is zero.
	const [p, q, r] = [d - a + 3 * (b - c), 2 * (a - 2 * b + c), b - a];
	const root = Math.sqrt(q * q - 4 * p * r);
	for (const t of Math.abs(p) > 1e-9 ? [(-q + root) / (2 * p), (-q - root) / (2 * p)] : [-r / q])
		if (t > 0 && t < 1) {
			const u = 1 - t;
			found.push(u * u * u * a + 3 * u * u * t * b + 3 * u * t * t * c + t * t * t * d);
		}
	return found;
}

/** The box around an outline itself, without the points its curves are drawn towards. */
function outlineBounds(segments: readonly PathSegment[]): Bounds {
	let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity];
	let [x, y] = [0, 0];
	for (const segment of segments) {
		if (segment.t === 'Z') continue;
		const curve = segment.t === 'C';
		for (const at of curve ? reach(x, segment.x1, segment.x2, segment.x) : [segment.x])
			[left, right] = [Math.min(left, at), Math.max(right, at)];
		for (const at of curve ? reach(y, segment.y1, segment.y2, segment.y) : [segment.y])
			[top, bottom] = [Math.min(top, at), Math.max(bottom, at)];
		[x, y] = [segment.x, segment.y];
	}
	return left <= right ? [left, top, right - left, bottom - top] : NOTHING;
}

/** The box around `box` after it is moved by `matrix`. */
export function movedBounds(matrix: AffineMatrix, [x, y, width, height]: Bounds): Bounds {
	const corners = [
		[x, y],
		[x + width, y],
		[x, y + height],
		[x + width, y + height],
	].map(([across, down]) => transformAffinePoint(matrix, across!, down!));
	const [xs, ys] = [corners.map((point) => point.x), corners.map((point) => point.y)];
	const [left, top] = [Math.min(...xs), Math.min(...ys)];
	return [left, top, Math.max(...xs) - left, Math.max(...ys) - top];
}

/** Measures each element once. Strokes do not count; a drawing's depth is bounded when it is read. */
export class SvgBounds {
	readonly #bounds = new Map<Element, Bounds | undefined>();
	constructor(
		readonly writer: PdfWriter,
		/** Whether an element may lie elsewhere than it says. */
		readonly doubtful: (element: Element) => boolean,
	) {}

	/** A `transform` as one map; `undefined` when it cannot be read. */
	matrix(transform: string | null): AffineMatrix | undefined {
		if (!transform) return IDENTITY_AFFINE;
		try {
			return this.writer
				.parseTransform(transform)
				.reduce<AffineMatrix>(composeAffine, IDENTITY_AFFINE);
		} catch {
			return undefined;
		}
	}

	/** From what an `<svg>` holds to the space it stands in, as the writer has it. */
	viewport(element: Element): AffineMatrix {
		const side = (name: string) => this.writer.number(element.getAttribute(name));
		const view = this.writer.viewBoxMatrix(element, side('width'), side('height'));
		return composeAffine([1, 0, 0, 1, side('x'), side('y')], view);
	}

	/** What an element covers in its own space; `undefined` when it holds text or is in doubt. */
	of(element: Element): Bounds | undefined {
		if (!this.#bounds.has(element)) this.#bounds.set(element, this.#measure(element));
		return this.#bounds.get(element);
	}

	#measure(element: Element): Bounds | undefined {
		const { writer } = this;
		const name = element.localName;
		if (name === 'text' || name === 'tspan' || this.doubtful(element)) return undefined;
		if (name === 'image') {
			const side = (attribute: string) => writer.number(element.getAttribute(attribute));
			return [side('x'), side('y'), side('width'), side('height')];
		}
		if (name !== 'g' && name !== 'svg') {
			const data = name === 'path' ? element.getAttribute('d') : writer.basicShapePath(element);
			return outlineBounds(writer.parsePath(data ?? '') ?? []);
		}
		const around = name === 'svg' ? this.viewport(element) : IDENTITY_AFFINE;
		let all: Bounds | undefined;
		for (const child of writer.childElements(element)) {
			if (/^(?:defs|clipPath|marker|mask|pattern|\w+Gradient)$/.test(child.localName)) continue;
			const box = this.of(child);
			if (box === NOTHING) continue;
			const matrix = this.matrix(child.getAttribute('transform'));
			if (!box || !matrix) return undefined;
			const [x, y, width, height] = movedBounds(composeAffine(around, matrix), box);
			if (!all) all = [x, y, width, height];
			else {
				const [left, top] = [Math.min(all[0], x), Math.min(all[1], y)];
				const right = Math.max(all[0] + all[2], x + width);
				all = [left, top, right - left, Math.max(all[1] + all[3], y + height) - top];
			}
		}
		return all ?? NOTHING;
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
