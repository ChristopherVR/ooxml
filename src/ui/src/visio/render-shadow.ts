import {
	type VisioFillGradient,
	type VisioMatrix,
	type VisioShadow,
	type VisioShape,
} from 'ooxml-core/visio';
import {
	composeVisioTransform,
	visioShadowCast,
	turnMatrix,
	type SolidRender,
} from 'ooxml-core/visio/ui';
import { fillPaint, linePaint } from './render-fill';
import type { RenderResources } from './render-resources';
import { matrix, safeColor, svgElement } from './render-svg';

let shadowId = 0;
/** Bounds what nested groups that each cast the shadow of all their members can add to a page. */
const MAX_CAST_COST = 20_000;

/** What casting shadows needs from the page being drawn. */
export interface ShadowContext {
	defs: SVGDefsElement;
	resources: RenderResources;
	pageHeight: number;
	warnings: Set<string>;
	/**
	 * What was drawn for each shape: its paths, the wrapper that turned them in 3-D and where a
	 * projected outline can reach. A group its layers hide is not `shown`; it only places members
	 * that are.
	 */
	drawn: Map<VisioShape, Drawn>;
	castCost: number;
	/** What each group covers with its members and their shadows, in its own inches. */
	boxes: Map<VisioShape, Box>;
}
interface Drawn {
	paths: SVGPathElement[];
	/** Those of a custom line pattern, whose fills are as strong as the line. */
	line?: Set<SVGPathElement>;
	shown: boolean;
	turned?: SVGGElement;
	bounds?: SolidRender['bounds'] | undefined;
}
type Box = readonly [left: number, bottom: number, right: number, top: number];

/** Counts work done again for the copies in a group's shadow. True once a page is over the limit. */
function overspent(context: ShadowContext, cost: number): boolean {
	context.castCost += cost;
	if (context.castCost <= MAX_CAST_COST) return false;
	context.warnings.add('Some shadows were omitted because they exceed the safe drawing limit.');
	return true;
}

const inColor = (gradient: VisioFillGradient, color: string): VisioFillGradient => ({
	...gradient,
	stops: gradient.stops.map((stop) => ({ ...stop, color })),
});
const fades = (gradient: VisioFillGradient | undefined) =>
	!!gradient?.stops.some((stop) => stop.opacity < 1);

/** Copies of a shape's own paths in one colour, each as strong as the paint it stands for. */
function silhouettes(
	shape: VisioShape,
	world: VisioMatrix,
	color: string,
	context: ShadowContext,
	inGroup: boolean,
): SVGElement[] {
	const { style } = shape;
	const { paths: sources, line: lines, turned } = context.drawn.get(shape) ?? {};
	if (!sources?.length) return [];
	const { defs, resources, pageHeight } = context;
	const cast = visioShadowCast(style);
	const fill =
		style.fillGradient && fades(style.fillGradient)
			? fillPaint(
					{ fill: color, fillGradient: inColor(style.fillGradient, color) },
					defs,
					resources,
					world,
					pageHeight,
				)
			: color;
	const line =
		style.lineGradient && fades(style.lineGradient)
			? linePaint(
					{ ...style, lineColor: color, lineGradient: inColor(style.lineGradient, color) },
					defs,
					resources,
					world,
					pageHeight,
					[shape.width, shape.height],
				)
			: color;
	const result: SVGPathElement[] = [];
	for (const source of sources) {
		const d = source.getAttribute('d') ?? '';
		// A shape's own shadow is drawn once; only the copies in groups can multiply.
		if (inGroup && overspent(context, 1 + d.length / 256)) break;
		const repeat = lines?.has(source);
		const stroke = source.getAttribute('stroke');
		const filled = source.getAttribute('fill') !== 'none' && (repeat ? cast.line : cast.fill) > 0;
		const stroked = !!stroke && stroke !== 'none' && cast.line > 0;
		const add = (withFill: boolean, withLine: boolean, opacity: number) => {
			const path = svgElement('path');
			path.setAttribute('d', d);
			path.setAttribute('fill', withFill ? (repeat ? color : fill) : 'none');
			path.setAttribute('stroke', withLine ? (repeat ? color : line) : 'none');
			if (opacity < 1) path.setAttribute('opacity', String(opacity));
			if (withLine)
				for (const name of [
					'stroke-width',
					'stroke-linejoin',
					'stroke-linecap',
					'stroke-dasharray',
				]) {
					const value = source.getAttribute(name);
					if (value !== null) path.setAttribute(name, value);
				}
			result.push(path);
		};
		if (repeat) {
			if (filled || stroked) add(filled, stroked, cast.line);
		} else if (filled && stroked && cast.fill === cast.line) add(true, true, cast.fill);
		else {
			if (filled) add(true, false, cast.fill);
			if (stroked) add(false, true, cast.line);
		}
	}
	// Its own shadow is drawn inside the wrapper that turns the shape; a copy brings its own.
	if (!inGroup || !turned?.hasAttribute('transform') || !result.length) return result;
	const wrapper = svgElement('g');
	wrapper.setAttribute('transform', turned.getAttribute('transform')!);
	wrapper.append(...result);
	return [wrapper];
}

/** All a group draws, in one colour: its own paths, its members' and the shadows of those. */
function groupSilhouettes(
	shape: VisioShape,
	world: VisioMatrix,
	color: string,
	context: ShadowContext,
): SVGElement[] {
	// Each member is visited for its shadow and for itself, so the visits double with every level.
	if (overspent(context, 1)) return [];
	const own = silhouettes(shape, world, color, context, true);
	const members: SVGElement[] = [];
	for (const child of shape.children) {
		// Only what was drawn: hidden members have no entry.
		const drawn = context.drawn.get(child);
		if (!drawn) continue;
		const childWorld = composeVisioTransform(world, child.transform);
		const group = svgElement('g');
		group.setAttribute('transform', matrix(child.transform));
		const shadow = drawn.shown && child.style.shadow;
		if (shadow) {
			const cast = castShadow(child, childWorld, { ...shadow, color }, context, true);
			if (cast) group.append(cast);
		}
		group.append(...groupSilhouettes(child, childWorld, color, context));
		if (group.childNodes.length) members.push(group);
	}
	return [...own, ...members];
}

/** Where a shadow falls in the shape's own inches: offsets are page inches (Y up). */
function placed(world: VisioMatrix, shadow: VisioShadow) {
	const [a, b, c, d] = world;
	const det = a * d - b * c;
	if (!Number.isFinite(det) || Math.abs(det) < 1e-12) return undefined;
	return {
		x: (d * shadow.offsetX - c * shadow.offsetY) / det,
		y: (-b * shadow.offsetX + a * shadow.offsetY) / det,
		blur: shadow.blur / Math.sqrt(Math.abs(det)),
	};
}
const around = (a: Box, b: Box): Box => [
	Math.min(a[0], b[0]),
	Math.min(a[1], b[1]),
	Math.max(a[2], b[2]),
	Math.max(a[3], b[3]),
];

const mapped = (box: Box, [a, b, c, d, e, f]: VisioMatrix): Box => {
	const corners = [box[0], box[2]].flatMap((x) =>
		[box[1], box[3]].map((y) => [a * x + c * y + e, b * x + d * y + f] as const),
	);
	const [xs, ys] = [corners.map(([x]) => x), corners.map(([, y]) => y)];
	return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
};
/** Where a shape's own outline is, seen from inside or from outside the wrapper that turns it. */
function ownBox(shape: VisioShape, context: ShadowContext, inside = false): Box {
	const { bounds, turned } = context.drawn.get(shape) ?? {};
	if (bounds) return [bounds.x, bounds.y, bounds.x + bounds.width, bounds.y + bounds.height];
	const { width, height } = shape;
	const box: Box = [
		Math.min(0, width),
		Math.min(0, height),
		Math.max(0, width),
		Math.max(0, height),
	];
	return turned && !inside ? mapped(box, turnMatrix(shape)) : box;
}

/** The local box of all a group draws: its members and their shadows can lie outside its own. */
function groupBox(shape: VisioShape, world: VisioMatrix, context: ShadowContext): Box {
	const known = context.boxes.get(shape);
	if (known) return known;
	let box = ownBox(shape, context);
	for (const child of shape.children) {
		const drawn = context.drawn.get(child);
		if (!drawn) continue;
		const childWorld = composeVisioTransform(world, child.transform);
		let covered = groupBox(child, childWorld, context);
		const shadow = drawn.shown && child.style.shadow;
		const at = shadow && placed(childWorld, shadow);
		if (at) {
			const [left, bottom, right, top] = shadow.group ? covered : ownBox(child, context);
			const pad = at.blur * 3;
			covered = around(covered, [
				left + at.x - pad,
				bottom + at.y - pad,
				right + at.x + pad,
				top + at.y + pad,
			]);
		}
		box = around(box, mapped(covered, child.transform));
	}
	context.boxes.set(shape, box);
	return box;
}

/**
 * A shape's outer shadow: what it draws, in the shadow colour, offset in page space and blurred.
 * The shape group may be rotated or flipped, so the offset is mapped back through the inverse of its
 * world transform.
 */
function castShadow(
	shape: VisioShape,
	world: VisioMatrix,
	shadow: VisioShadow,
	context: ShadowContext,
	inGroup = false,
): SVGGElement | undefined {
	if (shadow.opacity <= 0) return undefined;
	const at = placed(world, shadow);
	if (!at) return undefined;
	const color = safeColor(shadow.color, '#000000');
	const parts = shadow.group
		? groupSilhouettes(shape, world, color, context)
		: silhouettes(shape, world, color, context, inGroup);
	if (!parts.length) return undefined;
	const group = svgElement('g');
	group.dataset.shadow = '';
	group.setAttribute('transform', `translate(${at.x} ${at.y})`);
	group.setAttribute('opacity', String(shadow.opacity));
	group.setAttribute('pointer-events', 'none');
	group.setAttribute('aria-hidden', 'true');
	const { blur } = at;
	if (blur > 0) {
		const filter = svgElement('filter');
		filter.id = `visio-shadow-${++shadowId}`;
		// User-space bounds keep blurred shadows of zero-height lines visible.
		const [left, bottom, right, top] = shadow.group
			? groupBox(shape, world, context)
			: ownBox(shape, context, !inGroup);
		const pad = blur * 3 + Math.max(right - left, top - bottom) * 0.05;
		filter.setAttribute('filterUnits', 'userSpaceOnUse');
		filter.setAttribute('x', String(left - pad));
		filter.setAttribute('y', String(bottom - pad));
		filter.setAttribute('width', String(right - left + pad * 2));
		filter.setAttribute('height', String(top - bottom + pad * 2));
		const gaussian = svgElement('feGaussianBlur');
		gaussian.setAttribute('stdDeviation', String(blur / 2));
		filter.append(gaussian);
		context.defs.append(filter);
		group.setAttribute('filter', `url(#${filter.id})`);
	}
	group.append(...parts);
	return group;
}

/** The shadow of a drawn shape, to go beneath it; a `group` shadow needs its members drawn too. */
export const renderShadow = (
	shape: VisioShape,
	world: VisioMatrix,
	context: ShadowContext,
): SVGGElement | undefined =>
	shape.style.shadow && castShadow(shape, world, shape.style.shadow, context);
