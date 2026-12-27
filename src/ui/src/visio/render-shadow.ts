import {
	type VisioFillGradient,
	type VisioMatrix,
	type VisioShadow,
	type VisioShape,
} from 'ooxml-core/visio';
import {
	composeVisioTransform,
	invertVisioTransform,
	moveVisioBox,
	visioShadowCast,
	turnMatrix,
	type VisioBox,
	admitEffect,
	effectArea,
	SOFT_EDGES,
	SOFTNESS_OMITTED,
	spentAgain,
	spentSoFar,
	type EffectBudget,
	shapeBox,
} from 'ooxml-core/visio/ui';
import { drawnBoxes, type Drawn, type DrawnShapes } from './render-boxes';
import { fillPaint, linePaint } from './render-fill';
import {
	append,
	applyFilter,
	bounds,
	effectGroup,
	FILTER_UNITS,
	glowsWhole,
	scale,
	setAttributes,
} from './render-effects';
import type { RenderResources } from './render-resources';
import { note } from './render-silhouette';
import { matrix, safeColor, svgElement, uniqueId } from './render-svg';

/** Bounds what nested groups that each cast the shadow of all their members can add to a page. */
const MAX_CAST_COST = 20_000;

const OMITTED = 'Some shadows were omitted because they exceed the safe drawing limit.';

/** What casting shadows needs from the page being drawn. */
export interface ShadowContext extends EffectBudget {
	defs: SVGDefsElement;
	static: boolean;
	resources: RenderResources;
	pageHeight: number;
	drawn: DrawnShapes;
}

/**
 * Whether a group casts the shadow of all it draws. Visio also does so for a group that casts the
 * shadow of its own geometry (`shadowScope`), once it has a glow or a reflection; one without
 * geometry then still casts none.
 */
export const castsWhole = ({ kind, geometry, style }: VisioShape): boolean =>
	!!style.shadow &&
	(!!style.shadow.group ||
		(kind === 'group' && geometry.length > 0 && !!(style.glow || style.reflection)));

/** Counts work done again for the copies in a group's shadow. True once a page is over the limit. */
function overspent(context: ShadowContext, cost: number): boolean {
	context.castCost += cost;
	if (context.castCost <= MAX_CAST_COST) return false;
	context.warnings.add(OMITTED);
	return true;
}
/** The shadow of the glow of a member, while the page has room for it. */
const memberGlow = (context: ShadowContext, { glow }: Drawn, color: string) =>
	glow && !overspent(context, 1) && admitEffect(context, glow, OMITTED) ? [glow.draw(color)] : [];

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
	const drawn = context.drawn.get(shape);
	if (!drawn?.paths.length) return [];
	const { paths: sources, line: lines, turned, glow } = drawn;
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
	let result: SVGElement[] = [];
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
	if (drawn.soft && result.length) {
		const box = moveVisioBox(ownBox(shape, context, true), world);
		const area = effectArea(context, box, style.softEdges ?? 0, SOFT_EDGES);
		// It stays sharp once the page has no room for more.
		if (admitEffect(context, { area }, SOFTNESS_OMITTED)) {
			const soft = svgElement('g');
			soft.append(...result);
			applyFilter(soft, drawn.soft, true);
			result = [soft];
		}
	}
	// The glow casts a shadow with the shape.
	if (glow && !glowsWhole(shape))
		result.unshift(...(inGroup ? memberGlow(context, drawn, color) : [glow.draw(color)]));
	// Its own shadow is drawn inside the wrapper that turns the shape; a copy brings its own.
	if (!inGroup || !turned?.hasAttribute('transform') || !result.length) return result;
	const wrapper = svgElement('g');
	wrapper.setAttribute('transform', turned.getAttribute('transform')!);
	wrapper.append(...result);
	return [wrapper];
}

/**
 * All a group draws, in one colour: its own paths, its members' and the shadows and reflections of
 * those.
 */
function groupSilhouettes(
	shape: VisioShape,
	world: VisioMatrix,
	color: string,
	context: ShadowContext,
	member = false,
): SVGElement[] {
	// Each member is visited for its shadow and for itself, so the visits double with every level.
	if (overspent(context, 1)) return [];
	const own = silhouettes(shape, world, color, context, true);
	const members: SVGElement[] = [];
	for (const child of shape.children) {
		// Only what was drawn: hidden members have no entry.
		const drawn = context.drawn.get(child);
		if (!drawn) continue;
		const before = spentSoFar(context);
		const childWorld = composeVisioTransform(world, child.transform);
		const group = svgElement('g');
		group.setAttribute('transform', matrix(child.transform));
		const shadow = drawn.shown && child.style.shadow;
		if (shadow) {
			const cast = castShadow(child, childWorld, { ...shadow, color }, context, true);
			if (cast) group.append(cast);
		}
		group.append(...groupSilhouettes(child, childWorld, color, context, true));
		if (!group.childNodes.length) continue;
		members.push(group);
		const { mirror } = drawn;
		// Its reflection casts a shadow as well, which mirrors all of the above.
		if (mirror && admitEffect(context, spentAgain(context, before, mirror.area), OMITTED)) {
			const cast = svgElement('g');
			cast.id = uniqueId('visio-drawn');
			cast.append(...group.childNodes);
			group.append(mirror.draw(cast), cast);
		}
	}
	const drawn = context.drawn.get(shape);
	if (!drawn?.glow || !glowsWhole(shape)) return [...own, ...members];
	const halo = member ? memberGlow(context, drawn, color) : [drawn.glow.draw(color)];
	return [...halo, ...own, ...members];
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
/** Where a shape's own outline is, seen from inside or from outside the wrapper that turns it. */
function ownBox(shape: VisioShape, context: ShadowContext, inside = false): VisioBox {
	const { bounds, turned } = context.drawn.get(shape) ?? {};
	const box = shapeBox(shape, bounds);
	return turned && !bounds && !inside ? moveVisioBox(box, turnMatrix(shape)) : box;
}

/** The local box of all a group draws: its members and their effects can lie outside its own. */
function groupBox(shape: VisioShape, world: VisioMatrix, context: ShadowContext): VisioBox {
	const { painted } = drawnBoxes(shape, world, context.drawn);
	const inverse = invertVisioTransform(world);
	return painted && inverse ? moveVisioBox(painted, inverse) : ownBox(shape, context);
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
	const whole = castsWhole(shape);
	const parts = whole
		? groupSilhouettes(shape, world, color, context, inGroup)
		: silhouettes(shape, world, color, context, inGroup);
	if (!parts.length) return undefined;
	const group = effectGroup('shadow');
	setAttributes(group, { transform: `translate(${at.x} ${at.y})`, opacity: shadow.opacity });
	group.append(...parts);
	const { blur } = at;
	if (blur > 0) {
		const filter = svgElement('filter');
		filter.id = uniqueId('visio-shadow');
		// User-space bounds keep blurred shadows of zero-height lines visible.
		const box = whole ? groupBox(shape, world, context) : ownBox(shape, context, !inGroup);
		const halo = (shape.style.glow?.size ?? 0) / scale(world);
		bounds(filter, box, blur * 3 + halo + Math.max(box[2] - box[0], box[3] - box[1]) * 0.05);
		append(filter, 'feGaussianBlur', { stdDeviation: blur / 2 });
		context.defs.append(filter);
		applyFilter(group, filter);
		note(group, { reach: blur * 0.75 * FILTER_UNITS });
		context.shade += effectArea(context, moveVisioBox(box, world), shadow.blur);
	}
	return group;
}

/** The shadow of a drawn shape, to go beneath it; that of a whole group needs its members drawn too. */
export const renderShadow = (
	shape: VisioShape,
	world: VisioMatrix,
	context: ShadowContext,
): SVGGElement | undefined =>
	shape.style.shadow && castShadow(shape, world, shape.style.shadow, context);
