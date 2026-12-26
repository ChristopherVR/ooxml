import type { VisioFillGradient, VisioMatrix, VisioShadow, VisioShape } from 'ooxml-core/visio';
import { composeVisioTransform, visioShadowCast } from 'ooxml-core/visio/ui';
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
	/** The paths drawn for each shape, and the group that turned its members. */
	drawn: Map<VisioShape, { paths: SVGPathElement[]; host?: SVGGElement | undefined }>;
	castCost: number;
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
): SVGPathElement[] {
	const { style } = shape;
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
	for (const source of context.drawn.get(shape)?.paths ?? []) {
		const d = source.getAttribute('d') ?? '';
		// A shape's own shadow is drawn once; only the copies in groups can multiply.
		if (inGroup) context.castCost += 1 + d.length / 256;
		if (inGroup && context.castCost > MAX_CAST_COST) {
			context.warnings.add('Some shadows were omitted because they exceed the safe drawing limit.');
			break;
		}
		const stroke = source.getAttribute('stroke');
		const filled = source.getAttribute('fill') !== 'none' && cast.fill > 0;
		const stroked = !!stroke && stroke !== 'none' && cast.line > 0;
		const add = (withFill: boolean, withLine: boolean, opacity: number) => {
			const path = svgElement('path');
			path.setAttribute('d', d);
			path.setAttribute('fill', withFill ? fill : 'none');
			path.setAttribute('stroke', withLine ? line : 'none');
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
		if (filled && stroked && cast.fill === cast.line) add(true, true, cast.fill);
		else {
			if (filled) add(true, false, cast.fill);
			if (stroked) add(false, true, cast.line);
		}
	}
	return result;
}

/** All a group draws, in one colour: its own paths, its members' and the shadows of those. */
function groupSilhouettes(
	shape: VisioShape,
	world: VisioMatrix,
	color: string,
	context: ShadowContext,
): SVGElement[] {
	const own = silhouettes(shape, world, color, context, true);
	const members: SVGElement[] = [];
	for (const child of shape.children) {
		if (context.castCost > MAX_CAST_COST) break;
		// Only what was drawn: hidden members have no entry.
		if (!context.drawn.has(child)) continue;
		const childWorld = composeVisioTransform(world, child.transform);
		const group = svgElement('g');
		group.setAttribute('transform', matrix(child.transform));
		const shadow = child.style.shadow;
		if (shadow) {
			const cast = castShadow(child, childWorld, { ...shadow, color }, context, true);
			if (cast) group.append(cast);
		}
		group.append(...groupSilhouettes(child, childWorld, color, context));
		if (group.childNodes.length) members.push(group);
	}
	const host = context.drawn.get(shape)?.host;
	if (!host || !members.length) return [...own, ...members];
	const turned = host.cloneNode(false) as SVGGElement;
	turned.append(...members);
	return [...own, turned];
}

/** The local box a shape's shadow is blurred in; a group's members can lie outside its own box. */
function castBox(shape: VisioShape, shadow: VisioShadow): [number, number, number, number] {
	const box: [number, number, number, number] = [
		Math.min(0, shape.width),
		Math.min(0, shape.height),
		Math.max(0, shape.width),
		Math.max(0, shape.height),
	];
	if (!shadow.group) return box;
	for (const child of shape.children) {
		const [a, b, c, d, e, f] = child.transform;
		for (const [x, y] of [
			[0, 0],
			[child.width, 0],
			[0, child.height],
			[child.width, child.height],
		] as const) {
			box[0] = Math.min(box[0], a * x + c * y + e);
			box[1] = Math.min(box[1], b * x + d * y + f);
			box[2] = Math.max(box[2], a * x + c * y + e);
			box[3] = Math.max(box[3], b * x + d * y + f);
		}
	}
	return box;
}

/**
 * A shape's outer shadow: what it draws, in the shadow colour, offset in page space and blurred.
 * Offsets are page inches (Y up); the shape group may be rotated or flipped, so the offset is
 * mapped back through the inverse of its world transform.
 */
function castShadow(
	shape: VisioShape,
	world: VisioMatrix,
	shadow: VisioShadow,
	context: ShadowContext,
	inGroup = false,
): SVGGElement | undefined {
	if (shadow.opacity <= 0) return undefined;
	const [a, b, c, d] = world;
	const det = a * d - b * c;
	if (!Number.isFinite(det) || Math.abs(det) < 1e-12) return undefined;
	const color = safeColor(shadow.color, '#000000');
	const parts = shadow.group
		? groupSilhouettes(shape, world, color, context)
		: silhouettes(shape, world, color, context, inGroup);
	if (!parts.length) return undefined;
	const x = (d * shadow.offsetX - c * shadow.offsetY) / det;
	const y = (-b * shadow.offsetX + a * shadow.offsetY) / det;
	const group = svgElement('g');
	group.dataset.shadow = '';
	group.setAttribute('transform', `translate(${x} ${y})`);
	group.setAttribute('opacity', String(shadow.opacity));
	group.setAttribute('pointer-events', 'none');
	group.setAttribute('aria-hidden', 'true');
	const blur = shadow.blur / Math.sqrt(Math.abs(det));
	if (blur > 0) {
		const filter = svgElement('filter');
		filter.id = `visio-shadow-${++shadowId}`;
		// User-space bounds keep blurred shadows of zero-height lines visible.
		const [left, bottom, right, top] = castBox(shape, shadow);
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
