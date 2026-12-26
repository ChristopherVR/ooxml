import {
	parsePath,
	visioArrowPlacement,
	type VisioMatrix,
	type VisioShape,
} from 'ooxml-core/visio';
import type { ArrowGlyph } from './arrowheads';
import { matrix, safeColor, svgElement } from './render-svg';

let effectId = 0;
const COPIED = ['stroke-width', 'stroke-linejoin', 'stroke-linecap', 'stroke-dasharray'];

/**
 * Glow and soft edges as Visio 16 paints them, in shares of GlowSize and SoftEdgesSize. Fitted to the
 * opacity across the edge in its PNG exports (`scripts/office/visio/record-visio-glow.ps1`, sizes 1
 * to 40 pt at 300 and 600 dpi): the silhouette is widened or shrunk, then blurred.
 */
const GLOW = { spread: 0.45, blur: 1 / 6 };
const SOFT = { shrink: 0.86, blur: 1 / 3 };

type Box = readonly [left: number, bottom: number, right: number, top: number];

/** The shape's box in local inches with every outline drawn outside it (a bulging arc). */
function outlineBox(shape: VisioShape, paths: readonly SVGPathElement[]): Box {
	const x = [0, shape.width],
		y = [0, shape.height];
	let [left, right] = [Math.min(...x), Math.max(...x)];
	let [bottom, top] = [Math.min(...y), Math.max(...y)];
	const add = (px: number, py: number) => {
		left = Math.min(left, px);
		right = Math.max(right, px);
		bottom = Math.min(bottom, py);
		top = Math.max(top, py);
	};
	for (const path of paths)
		for (const segment of parsePath(path.getAttribute('d') ?? '') ?? []) {
			if (segment.t === 'Z') continue;
			add(segment.x, segment.y);
			if (segment.t !== 'C') continue;
			add(segment.x1, segment.y1);
			add(segment.x2, segment.y2);
		}
	return [left, bottom, right, top];
}
/** Filter bounds in the shape's local inches, padded by `pad`. */
function bounds(filter: SVGFilterElement, box: Box, pad: number): void {
	filter.setAttribute('filterUnits', 'userSpaceOnUse');
	filter.setAttribute('x', String(box[0] - pad));
	filter.setAttribute('y', String(box[1] - pad));
	filter.setAttribute('width', String(box[2] - box[0] + pad * 2));
	filter.setAttribute('height', String(box[3] - box[1] + pad * 2));
}
/** How far strokes and arrowheads reach beyond the outlines. */
function strokeReach(shape: VisioShape, arrows: Arrows): number {
	let reach = shape.style.lineWidth;
	for (const { path } of [...arrows.values()].flat())
		for (const value of path.match(/-?\d+(?:\.\d+)?(?:e-?\d+)?/gi) ?? [])
			reach = Math.max(reach, Math.abs(Number(value)) + shape.style.lineWidth);
	return reach;
}
/** The arrowheads drawn on each outline. */
type Arrows = ReadonlyMap<SVGPathElement, readonly ArrowGlyph[]>;
function primitive<K extends keyof SVGElementTagNameMap>(
	filter: SVGFilterElement,
	name: K,
	attributes: Record<string, string | number>,
): SVGElementTagNameMap[K] {
	const node = svgElement(name);
	for (const [key, value] of Object.entries(attributes)) node.setAttribute(key, String(value));
	filter.append(node);
	return node;
}
/** The local scale of the shape's world transform, to keep effect sizes in page inches. */
const scale = (world: VisioMatrix) =>
	Math.sqrt(Math.abs(world[0] * world[3] - world[1] * world[2])) || 1;
function copies(
	paths: readonly SVGPathElement[],
	paint: (source: SVGPathElement) => [string, string],
) {
	return paths.map((source) => {
		const path = svgElement('path');
		path.setAttribute('d', source.getAttribute('d') ?? '');
		const [fill, stroke] = paint(source);
		path.setAttribute('fill', fill);
		path.setAttribute('stroke', stroke);
		for (const name of COPIED) {
			const value = source.getAttribute(name);
			if (value !== null) path.setAttribute(name, value);
		}
		return path;
	});
}

/** Whether a fill or line shows at all: Visio gives a fully transparent one no glow. */
const painted = (path: SVGPathElement, name: 'fill' | 'stroke') =>
	(path.getAttribute(name) ?? 'none') !== 'none' &&
	Number(path.getAttribute(`${name}-opacity`) ?? 1) > 0.001;

/**
 * Both ends of every open part of a path: the edges across them, and the half squares that extended
 * caps add before those edges.
 */
function bluntEnds(d: string, width: number, beyond: number): { edges: string; squares: string } {
	const edges: string[] = [],
		squares: string[] = [];
	for (const [part] of d.matchAll(/M[^M]*/g))
		for (const side of ['start', 'end'] as const) {
			const place = visioArrowPlacement(part, side, beyond);
			if (!place) continue;
			const [x, y, , , right, top] = place;
			const across = [(-y * width) / 2, (x * width) / 2] as const;
			edges.push(
				`M ${right - across[0]} ${top - across[1]} L ${right + across[0]} ${top + across[1]}`,
			);
			if (beyond) squares.push(`M ${right - x * beyond} ${top - y * beyond} L ${right} ${top}`);
		}
	return { edges: edges.join(' '), squares: squares.join(' ') };
}

/**
 * The shape's silhouette in one colour, widened by `spread` on every side: wider strokes with round
 * joins and caps, which give the rounded corners Visio paints.
 */
function glowOutlines(
	paths: readonly SVGPathElement[],
	arrows: Arrows,
	color: string,
	spread: number,
): SVGPathElement[] {
	const out: SVGPathElement[] = [];
	const add = (d: string, fill: boolean, width: number, transform?: VisioMatrix, cap = 'round') => {
		const path = svgElement('path');
		path.setAttribute('d', d);
		if (transform) path.setAttribute('transform', matrix(transform));
		path.setAttribute('fill', fill ? color : 'none');
		path.setAttribute('stroke', color);
		path.setAttribute('stroke-width', String(width + spread * 2));
		path.setAttribute('stroke-linejoin', 'round');
		path.setAttribute('stroke-linecap', cap);
		out.push(path);
		return path;
	};
	for (const path of paths) {
		const fill = painted(path, 'fill');
		const stroked = painted(path, 'stroke');
		if (!stroked && !fill && !arrows.has(path)) continue;
		const d = path.getAttribute('d') ?? '';
		const width = stroked ? Number(path.getAttribute('stroke-width')) || 0 : 0;
		const cap = path.getAttribute('stroke-linecap');
		const dash = path.getAttribute('stroke-dasharray');
		const blunt = !fill && !dash && (cap === 'butt' || cap === 'square');
		const line = add(d, fill, width, undefined, blunt ? 'butt' : 'round');
		if (dash && !fill) line.setAttribute('stroke-dasharray', dash);
		if (blunt) {
			// Widen each blunt end itself.
			const ends = bluntEnds(d, width, cap === 'square' ? width / 2 : 0);
			if (ends.squares) add(ends.squares, false, width, undefined, 'butt');
			if (ends.edges) add(ends.edges, false, 0);
		}
		for (const arrow of arrows.get(path) ?? []) {
			const place = visioArrowPlacement(d, arrow.side, arrow.setback);
			if (place) add(arrow.path, arrow.filled, arrow.filled ? 0 : width, place);
		}
	}
	return out;
}

/**
 * Glow: the shape's silhouette (with its arrowheads) in the glow colour, widened and blurred, drawn
 * beneath the shape. Soft edges: the shape's geometry masked by its own shrunk, blurred silhouette.
 * Reflection: a copy mirrored about the shape's bottom edge, faded by a gradient mask.
 */
export function renderShapeEffects(
	shape: VisioShape,
	paths: readonly SVGPathElement[],
	defs: SVGDefsElement,
	world: VisioMatrix,
	arrows: Arrows = new Map(),
): { below: SVGGElement[]; geometryFilter?: string } {
	const { glow, softEdges, reflection } = shape.style;
	const below: SVGGElement[] = [];
	if (!paths.length || !(glow || softEdges || reflection)) return { below };
	const unit = scale(world);
	const box = outlineBox(shape, paths);
	const reach = strokeReach(shape, arrows);
	if (reflection) {
		const group = svgElement('g');
		group.dataset.reflection = '';
		group.setAttribute('pointer-events', 'none');
		group.setAttribute('aria-hidden', 'true');
		const distance = reflection.distance / unit;
		const height = Math.max(Math.abs(shape.height), 1e-6);
		// Local y is up and the bottom edge is y = 0: mirror below it, `distance` further down.
		group.setAttribute('transform', `matrix(1 0 0 -1 0 ${-distance})`);
		const mask = svgElement('mask');
		mask.id = `visio-reflection-${++effectId}`;
		mask.setAttribute('maskUnits', 'userSpaceOnUse');
		mask.setAttribute('maskContentUnits', 'userSpaceOnUse');
		const gradient = svgElement('linearGradient');
		gradient.id = `${mask.id}-fade`;
		gradient.setAttribute('gradientUnits', 'userSpaceOnUse');
		for (const [name, value] of [
			['x1', 0],
			['y1', 0],
			['x2', 0],
			['y2', height * reflection.size],
		] as const)
			gradient.setAttribute(name, String(value));
		for (const [offset, opacity] of [
			[0, reflection.opacity],
			[1, 0],
		] as const) {
			const stop = svgElement('stop');
			stop.setAttribute('offset', String(offset));
			stop.setAttribute('stop-color', '#ffffff');
			stop.setAttribute('stop-opacity', String(opacity));
			gradient.append(stop);
		}
		const pad = Math.max(Math.abs(shape.width), height);
		const rect = svgElement('rect');
		for (const [name, value] of [
			['x', Math.min(0, shape.width) - pad],
			['y', -pad],
			['width', Math.abs(shape.width) + pad * 2],
			['height', height + pad * 2],
		] as const)
			rect.setAttribute(name, String(value));
		rect.setAttribute('fill', `url(#${gradient.id})`);
		mask.append(rect);
		defs.append(gradient, mask);
		group.setAttribute('mask', `url(#${mask.id})`);
		const blur = reflection.blur / unit;
		const content = svgElement('g');
		if (blur > 0) {
			const filter = svgElement('filter');
			filter.id = `visio-reflection-blur-${++effectId}`;
			bounds(filter, box, blur * 3 + reach);
			primitive(filter, 'feGaussianBlur', { stdDeviation: blur / 2 });
			defs.append(filter);
			content.setAttribute('filter', `url(#${filter.id})`);
		}
		content.append(
			...copies(paths, (source) => [
				source.getAttribute('fill') ?? 'none',
				source.getAttribute('stroke') ?? 'none',
			]),
		);
		group.append(content);
		below.push(group);
	}
	if (glow) {
		const size = glow.size / unit;
		const group = svgElement('g');
		group.dataset.glow = '';
		group.setAttribute('pointer-events', 'none');
		group.setAttribute('aria-hidden', 'true');
		group.setAttribute('opacity', String(glow.opacity));
		const filter = svgElement('filter');
		filter.id = `visio-glow-${++effectId}`;
		const spread = GLOW.spread * size,
			sigma = GLOW.blur * size;
		bounds(filter, box, spread + sigma * 3 + reach);
		primitive(filter, 'feGaussianBlur', { stdDeviation: sigma });
		group.setAttribute('filter', `url(#${filter.id})`);
		group.append(...glowOutlines(paths, arrows, safeColor(glow.color, '#000000'), spread));
		if (group.hasChildNodes()) {
			defs.append(filter);
			below.push(group);
		}
	}
	if (!softEdges) return { below };
	const radius = softEdges / unit;
	const filter = svgElement('filter');
	filter.id = `visio-soft-edges-${++effectId}`;
	bounds(filter, box, reach);
	// The mask is the opaque silhouette: a see-through fill keeps its own opacity inside it.
	const seen = [shape.style.fillOpacity, shape.style.lineOpacity].filter((value) => value > 0.001);
	const opacity = Math.min(1, ...seen);
	if (opacity < 1) {
		const solid = primitive(filter, 'feComponentTransfer', { in: 'SourceAlpha', result: 'solid' });
		const alpha = svgElement('feFuncA');
		alpha.setAttribute('type', 'linear');
		alpha.setAttribute('slope', String(1 / opacity));
		solid.append(alpha);
	}
	primitive(filter, 'feMorphology', {
		in: opacity < 1 ? 'solid' : 'SourceAlpha',
		operator: 'erode',
		radius: radius * SOFT.shrink,
		result: 'inner',
	});
	primitive(filter, 'feGaussianBlur', {
		in: 'inner',
		stdDeviation: radius * SOFT.blur,
		result: 'edge',
	});
	primitive(filter, 'feComposite', { in: 'SourceGraphic', in2: 'edge', operator: 'in' });
	defs.append(filter);
	return { below, geometryFilter: `url(#${filter.id})` };
}
