// Its own module: only the effects need it, which are loaded on demand.
import { parsePath } from '../../geometry/absolute-svg-path';
import { composeAffine, type AffineMatrix } from '../../geometry/affine';
import { transformAffinePoint } from '../../geometry/affine-point';

export interface SvgBox {
	x: number;
	y: number;
	width: number;
	height: number;
}

interface Edges {
	left: number;
	top: number;
	right: number;
	bottom: number;
}

/** What an open `<g>` puts on its content; `hidden` content is not part of the object's outline. */
interface Level {
	matrix: AffineMatrix;
	clip?: Edges | undefined;
	hidden: boolean;
}

/** Elements that draw nothing where they stand. */
const DEFINITIONS =
	/^(?:defs|clipPath|mask|symbol|marker|pattern|linearGradient|radialGradient|filter|title|desc|style)$/u;

/** Widths and heights of letters in shares of the text size, for text whose font is not read here. */
const LETTER = { width: 0.5, above: 0.75, below: 0.2 };

const nothing = (): Edges => ({
	left: Infinity,
	top: Infinity,
	right: -Infinity,
	bottom: -Infinity,
});

const value = (attributes: string, name: string): string | undefined => {
	const start = attributes.indexOf(` ${name}="`);
	if (start < 0) return undefined;
	const from = start + name.length + 3;
	return attributes.slice(from, attributes.indexOf('"', from));
};
const size = (attributes: string, name: string, fallback = 0): number => {
	const number = Number.parseFloat(value(attributes, name) ?? '');
	return Number.isFinite(number) ? number : fallback;
};

/** The transform list of an element this exporter wrote. */
function transformOf(attributes: string, outer: AffineMatrix): AffineMatrix {
	let matrix = outer;
	for (const [, name, list] of (value(attributes, 'transform') ?? '').matchAll(
		/([a-z]+)\(([^)]*)\)/giu,
	)) {
		const [a = 0, b, c, d = 0, e = 0, f = 0] = (list ?? '').split(/[\s,]+/u).map(Number);
		const turn = (a * Math.PI) / 180;
		const [cos, sin] = [Math.cos(turn), Math.sin(turn)];
		const [x, y] = [b ?? 0, c ?? 0];
		const own: AffineMatrix | undefined =
			name === 'translate'
				? [1, 0, 0, 1, a, x]
				: name === 'scale'
					? [a, 0, 0, b ?? a, 0, 0]
					: name === 'rotate'
						? [cos, sin, -sin, cos, x - cos * x + sin * y, y - sin * x - cos * y]
						: name === 'matrix'
							? [a, x, y, d, e, f]
							: undefined;
		if (own?.every(Number.isFinite)) matrix = composeAffine(matrix, own);
	}
	return matrix;
}

/** The turning points of one coordinate of a cubic curve. */
function curveExtremes(p0: number, p1: number, p2: number, p3: number): number[] {
	const a = p3 - 3 * p2 + 3 * p1 - p0;
	const b = 2 * (p2 - 2 * p1 + p0);
	const c = p1 - p0;
	const root = Math.sqrt(b * b - 4 * a * c);
	const times = Math.abs(a) < 1e-9 ? [-c / b] : [(-b + root) / (2 * a), (-b - root) / (2 * a)];
	return times
		.filter((t) => t > 0 && t < 1)
		.map((t) => {
			const u = 1 - t;
			return u * u * u * p0 + 3 * u * u * t * p1 + 3 * u * t * t * p2 + t * t * t * p3;
		});
}

function pathEdges(d: string, matrix: AffineMatrix, edges: Edges): void {
	let last = { x: 0, y: 0 };
	for (const part of parsePath(d) ?? []) {
		if (part.t === 'Z') continue;
		const end = transformAffinePoint(matrix, part.x, part.y);
		include(edges, [end.x], [end.y]);
		if (part.t === 'C') {
			const one = transformAffinePoint(matrix, part.x1, part.y1);
			const two = transformAffinePoint(matrix, part.x2, part.y2);
			include(
				edges,
				curveExtremes(last.x, one.x, two.x, end.x),
				curveExtremes(last.y, one.y, two.y, end.y),
			);
		}
		last = end;
	}
}

function include(edges: Edges, xs: readonly number[], ys: readonly number[]): void {
	for (const x of xs) {
		edges.left = Math.min(edges.left, x);
		edges.right = Math.max(edges.right, x);
	}
	for (const y of ys) {
		edges.top = Math.min(edges.top, y);
		edges.bottom = Math.max(edges.bottom, y);
	}
}

function boxEdges(box: SvgBox, matrix: AffineMatrix, edges: Edges): void {
	for (const x of [box.x, box.x + box.width])
		for (const y of [box.y, box.y + box.height]) {
			const point = transformAffinePoint(matrix, x, y);
			include(edges, [point.x], [point.y]);
		}
}

/** An ellipse stays one in every affine frame, so its edges are known without its curve. */
function ellipseEdges(attributes: string, matrix: AffineMatrix, edges: Edges): void {
	const radius = size(attributes, 'r');
	const [rx, ry] = [size(attributes, 'rx', radius), size(attributes, 'ry', radius)];
	const centre = transformAffinePoint(matrix, size(attributes, 'cx'), size(attributes, 'cy'));
	const dx = Math.hypot(matrix[0] * rx, matrix[2] * ry);
	const dy = Math.hypot(matrix[1] * rx, matrix[3] * ry);
	include(edges, [centre.x - dx, centre.x + dx], [centre.y - dy, centre.y + dy]);
}

const box = (attributes: string): SvgBox => ({
	x: size(attributes, 'x'),
	y: size(attributes, 'y'),
	width: size(attributes, 'width'),
	height: size(attributes, 'height'),
});

/** The words between the tags of markup, a letter for each reference. An attribute holds no `>`. */
const wordsOf = (markup: string): string =>
	markup
		.split('<')
		.map((piece, index) => (index ? piece.slice(piece.indexOf('>') + 1) : piece))
		.join('')
		.replace(/&\w+;/gu, '.');

/** The lines of a `<text>` and its placed parts, by the usual width of a letter. */
function textEdges(attributes: string, content: string, matrix: AffineMatrix, edges: Edges): void {
	const em = size(attributes, 'font-size', 16);
	const anchor = value(attributes, 'text-anchor');
	const place = (at: string, words: string) => {
		const width = size(at, 'textLength', words.length * LETTER.width * em);
		const x = size(at, 'x', size(attributes, 'x'));
		const start = anchor === 'middle' ? width / 2 : anchor === 'end' ? width : 0;
		const y = size(at, 'y', size(attributes, 'y')) - LETTER.above * em;
		const height = (LETTER.above + LETTER.below) * em;
		if (words.trim()) boxEdges({ x: x - start, y, width, height }, matrix, edges);
	};
	const parts = content.split('<tspan');
	place(attributes, wordsOf(parts[0] ?? ''));
	for (const part of parts.slice(1)) {
		const close = part.indexOf('>');
		place(part.slice(0, close), wordsOf(part.slice(close + 1)));
	}
}

/**
 * The box around what a piece of this exporter's own markup paints, seen through `frame`.
 * PowerPoint aligns shadows and reflections to it, outlines included, and not to the object's
 * frame. Shadows and reflections already in the markup are no part of it. `definitions` hold the
 * clip paths the markup names.
 */
export function svgInkBounds(
	markup: string,
	frame: AffineMatrix,
	definitions: readonly string[] = [],
): SvgBox | undefined {
	const all = nothing();
	const levels: Level[] = [{ matrix: frame, hidden: false }];
	let clips: Map<string | undefined, string> | undefined;
	const clipEdges = (reference: string, matrix: AffineMatrix): Edges | undefined => {
		clips ??= new Map(
			definitions
				.filter((definition) => definition.startsWith('<clipPath'))
				.map((definition) => [value(definition.slice(0, 200), 'id'), definition]),
		);
		const clip = clips.get(/#([^)]+)/u.exec(reference)?.[1]);
		const inside = clip ? svgInkBounds(clip.slice(clip.indexOf('>') + 1), matrix) : undefined;
		return (
			inside && {
				left: inside.x,
				top: inside.y,
				right: inside.x + inside.width,
				bottom: inside.y + inside.height,
			}
		);
	};
	const tag = /<(\/?)([a-zA-Z]+)((?:[^a-zA-Z<>][^<>]*)?)>/gu;
	for (let found = tag.exec(markup); found; found = tag.exec(markup)) {
		const [, closing, name = '', attributes = ''] = found;
		const level = levels.at(-1)!;
		const holds = name === 'g' || name === 'svg';
		if (closing) {
			if (holds && levels.length > 1) levels.pop();
			continue;
		}
		const open = !attributes.endsWith('/');
		if (DEFINITIONS.test(name)) {
			const end = open ? markup.indexOf(`</${name}>`, tag.lastIndex) : -1;
			if (end >= 0) tag.lastIndex = end;
			continue;
		}
		const matrix = transformOf(attributes, level.matrix);
		if (name === 'g') {
			if (!open) continue;
			const reference = value(attributes, 'clip-path');
			levels.push({
				matrix,
				clip: (reference && clipEdges(reference, matrix)) || level.clip,
				hidden: level.hidden || attributes.includes(' data-reflection="'),
			});
			continue;
		}
		// The inside of a drawing of its own (a chart, an equation) lies in its box.
		if (name === 'svg' && open) levels.push({ ...level, hidden: true });
		if (level.hidden) continue;
		const own = nothing();
		if (name === 'text') {
			const end = markup.indexOf('</text>', tag.lastIndex);
			if (end < 0) continue;
			textEdges(attributes, markup.slice(tag.lastIndex, end), matrix, own);
			tag.lastIndex = end;
		} else {
			const stroke = value(attributes, 'stroke');
			const line = stroke === undefined || stroke === 'transparent' ? 'none' : stroke;
			const picture = name === 'image' || name === 'svg';
			if (!picture && line === 'none' && value(attributes, 'fill') === 'none') continue;
			if (name === 'path') pathEdges(value(attributes, 'd') ?? '', matrix, own);
			else if (name === 'rect' || picture) boxEdges(box(attributes), matrix, own);
			else if (name === 'ellipse' || name === 'circle') ellipseEdges(attributes, matrix, own);
			else if (name === 'line')
				pathEdges(
					`M${size(attributes, 'x1')} ${size(attributes, 'y1')}L${size(attributes, 'x2')} ${size(attributes, 'y2')}`,
					matrix,
					own,
				);
			else if (name === 'polygon' || name === 'polyline')
				pathEdges(`M${value(attributes, 'points') ?? ''}`, matrix, own);
			if (line !== 'none') {
				// The usual arrow head is three times as wide as its line.
				const width = size(attributes, 'stroke-width', 1) * (/ marker-/u.test(attributes) ? 3 : 1);
				const half =
					(width / 2) * Math.sqrt(Math.abs(matrix[0] * matrix[3] - matrix[1] * matrix[2]));
				own.left -= half;
				own.top -= half;
				own.right += half;
				own.bottom += half;
			}
		}
		const { clip } = level;
		all.left = Math.min(all.left, Math.max(own.left, clip?.left ?? -Infinity));
		all.top = Math.min(all.top, Math.max(own.top, clip?.top ?? -Infinity));
		all.right = Math.max(all.right, Math.min(own.right, clip?.right ?? Infinity));
		all.bottom = Math.max(all.bottom, Math.min(own.bottom, clip?.bottom ?? Infinity));
	}
	const [width, height] = [all.right - all.left, all.bottom - all.top];
	return width >= 0 && height >= 0 && Number.isFinite(width + height)
		? { x: all.left, y: all.top, width, height }
		: undefined;
}
