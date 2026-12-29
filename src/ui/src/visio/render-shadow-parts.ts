import {
	visioArrowPlacement,
	type VisioMatrix,
	type VisioShadow,
	type VisioShape,
} from 'ooxml-core/visio';
import {
	composeVisioTransform,
	joinVisioBoxes,
	moveVisioBox,
	padVisioBox,
	readVisioTransform,
	shadowGradient,
	visioPathBox,
	visioShadowCast,
	type VisioBox,
	admitEffect,
	effectArea,
	SOFT_EDGES,
	SOFTNESS_OMITTED,
	type EffectBudget,
	shapeBox,
} from 'ooxml-core/visio/ui';
import { placedGlyph } from './arrowheads';
import type { Drawn, DrawnShapes } from './render-boxes';
import { fillPaint, linePaint } from './render-fill';
import { applyFilter, glowsWhole, scale, setAttributes, wideStroke } from './render-effects';
import type { RenderResources } from './render-resources';
import { note, noted, repeat } from './render-silhouette';
import { svgElement, uniqueId } from './render-svg';

/** Bounds what nested groups that each cast the shadow of all their members can add to a page. */
const MAX_CAST_COST = 20_000;

export const OMITTED = 'Some shadows were omitted because they exceed the safe drawing limit.';

/** What casting shadows needs from the page being drawn. */
export interface ShadowContext extends EffectBudget {
	defs: SVGDefsElement;
	static: boolean;
	resources: RenderResources;
	pageHeight: number;
	drawn: DrawnShapes;
}

/** Counts work done again for the copies in a group's shadow. True once a page is over the limit. */
export function overspent(context: ShadowContext, cost: number): boolean {
	context.castCost += cost;
	if (context.castCost <= MAX_CAST_COST) return false;
	context.warnings.add(OMITTED);
	return true;
}
/** The shadow of the glow of a member, while the page has room for it. */
export const memberGlow = (context: ShadowContext, { glow }: Drawn, color: string) =>
	glow && !overspent(context, 1) && admitEffect(context, glow, OMITTED) ? [glow.draw(color)] : [];

/** Copies of what was drawn, in the colour of a shadow, and where on the page that is. */
export interface Part {
	nodes: SVGElement[];
	box?: VisioBox | undefined;
}
export const reaches = (part: Part, box: VisioBox | undefined): void => {
	if (box) part.box = joinVisioBoxes(part.box, box);
};
/** Where Visio 16 takes the lines of a text to be, about which it scales and slants their shadow. */
const TEXT_ROOM = { side: 0.5, above: 0.3, below: 0.46 };

/**
 * A text or a picture shown again: the filter of the shadow gives it one colour. It takes no more
 * than a reference, so that the text is in the page once.
 */
function repeated(node: SVGElement, context: ShadowContext): SVGElement[] {
	if (overspent(context, 1 + node.querySelectorAll('*').length)) return [];
	node.id ||= uniqueId('visio-drawn');
	const use = note(repeat(node.id, context.static), { repeats: node });
	use.dataset.cast = '';
	return [use];
}
/**
 * The matrix that a copy of a shape's text or picture still needs to lie where a 3-D rotation has
 * them. The shape's own shadow is inside the wrapper that turns it, unless its outline is projected.
 */
function planeOf(shape: VisioShape, context: ShadowContext, inGroup: boolean): string | undefined {
	const { turned, plane } = context.drawn.get(shape) ?? {};
	return inGroup || !turned?.hasAttribute('transform') ? plane : undefined;
}
function inPlane(nodes: SVGElement[], plane: string | undefined): SVGElement[] {
	if (!plane || !nodes.length) return nodes;
	const wrapper = svgElement('g');
	wrapper.setAttribute('transform', plane);
	wrapper.append(...nodes);
	return [wrapper];
}
/**
 * Text that stays flat on a shape turned in 3-D has a turned shadow in Visio 16 where the shape has a
 * line, and none where it has not; that of a group turns it if the group is turned (`inTurned`), and
 * leaves it flat if it is not (`flat-text-shadow-native.md`).
 */
export function castText(
	shape: VisioShape,
	world: VisioMatrix,
	context: ShadowContext,
	inGroup: boolean,
	inTurned: boolean,
): Part {
	const { text, turned, paths } = context.drawn.get(shape) ?? {};
	const flat = !!text && !!turned && !!shape.style.rotation3d?.keepTextFlat;
	if (
		flat &&
		!inGroup &&
		!paths!.some((path) => (path.getAttribute('stroke') ?? 'none') !== 'none')
	)
		return { nodes: [] };
	const plane = flat && inGroup && !inTurned ? undefined : planeOf(shape, context, inGroup);
	const copies = text?.hasChildNodes() ? repeated(text, context) : [];
	if (flat) for (const copy of copies) copy.dataset.flatText = '';
	const part: Part = { nodes: inPlane(copies, plane) };
	const block = text && noted(text)?.block;
	if (!block || !part.nodes.length) return part;
	const { side, above, below } = TEXT_ROOM;
	const size = shape.text.fontSize;
	const [left, top, right, bottom] = block;
	reaches(
		part,
		moveVisioBox(
			[left - side * size, top - above * size, right + side * size, bottom + below * size],
			composeVisioTransform(
				plane ? composeVisioTransform(world, readVisioTransform(plane)) : world,
				readVisioTransform(text.getAttribute('transform')),
			),
		),
	);
	return part;
}

/** Copies of a shape's own paths in one colour, each as strong as the paint it stands for. */
export function silhouettes(
	shape: VisioShape,
	world: VisioMatrix,
	color: string,
	context: ShadowContext,
	inGroup: boolean,
	ownShadow?: VisioShadow,
): Part {
	const { style } = shape;
	const part: Part = { nodes: [] };
	const drawn = context.drawn.get(shape);
	if (!drawn) return part;
	const { paths: sources, line: lines, turned, glow, arrows } = drawn;
	const { defs, resources, pageHeight } = context;
	const turn = inGroup && turned?.getAttribute('transform');
	const place = turn ? composeVisioTransform(world, readVisioTransform(turn)) : world;
	const unit = scale(place);
	const cast = visioShadowCast(style);
	const fillGradient = shadowGradient(style.fillGradient, color);
	const lineGradient = shadowGradient(style.lineGradient, color);
	const page = [defs, resources, world, pageHeight] as const;
	// The lines of a hatch cast the shadow, not the gaps between them.
	const hatch = sources.length ? resources.shadowHatch(style, color) : undefined;
	const fill = !sources.length
		? color
		: hatch
			? fillPaint({ fill: color, fillPattern: hatch.tile }, ...page)
			: fillGradient
				? fillPaint({ fill: color, fillGradient }, ...page)
				: color;
	// The tile of a hatch is see-through by itself.
	const fillStrength = hatch ? 1 : cast.fill;
	const line =
		lineGradient && sources.length
			? linePaint({ ...style, lineColor: color, lineGradient }, ...page, [
					shape.width,
					shape.height,
				])
			: color;
	let result: SVGElement[] = [];
	for (const source of sources) {
		// placedShadow already moves a shape's own shadow behind its face. A member
		// contributing to a group's shadow still needs the outline of its back.
		const rear = ownShadow ? undefined : noted(source)?.rear?.();
		const d = rear ?? source.getAttribute('d') ?? '';
		// A shape's own shadow is drawn once; only the copies in groups can multiply.
		if (inGroup && overspent(context, 1 + d.length / 256)) break;
		const repeat = lines?.has(source);
		const stroke = source.getAttribute('stroke');
		const filled = source.getAttribute('fill') !== 'none' && (repeat ? cast.line : cast.fill) > 0;
		const stroked = !!stroke && stroke !== 'none' && cast.line > 0;
		const width = Number(source.getAttribute('stroke-width')) || 0;
		if (filled || stroked) {
			const box = visioPathBox(d, place);
			reaches(part, box && padVisioBox(box, stroked ? (width * unit) / 2 : 0));
		}
		const add = (withFill: boolean, withLine: boolean, opacity: number) => {
			const path = svgElement('path');
			path.setAttribute('d', d);
			const rule = source.getAttribute('fill-rule');
			if (withFill && rule) path.setAttribute('fill-rule', rule);
			path.setAttribute('fill', withFill ? (repeat ? color : fill) : 'none');
			if (withFill && hatch && !repeat) path.setAttribute('data-even-fill', hatch.even);
			path.setAttribute('stroke', withLine ? (repeat ? color : line) : 'none');
			if (opacity < 1) path.setAttribute('opacity', String(opacity));
			if (withLine)
				for (const name of [
					'stroke-width',
					'stroke-linejoin',
					'stroke-miterlimit',
					'stroke-linecap',
					'stroke-dasharray',
					'stroke-dashoffset',
				]) {
					const value = source.getAttribute(name);
					if (value !== null) path.setAttribute(name, value);
				}
			result.push(path);
		};
		if (repeat) {
			if (filled || stroked) add(filled, stroked, cast.line);
		} else if (filled && stroked && fillStrength === 1 && cast.line === 1) add(true, true, 1);
		else {
			// Where both can be seen through, the shadow is darker where they overlap.
			if (filled) add(true, false, fillStrength);
			if (stroked) add(false, true, cast.line);
		}
		for (const arrow of (cast.line > 0 && arrows?.get(source)) || []) {
			const at = visioArrowPlacement(d, arrow.side, arrow.setback);
			if (!at) continue;
			const head = svgElement('path');
			setAttributes(head, {
				d: placedGlyph(arrow, at),
				fill: arrow.filled ? line : 'none',
			});
			if (!arrow.filled) setAttributes(head, wideStroke(line, style.lineWidth, 0));
			if (cast.line < 1) head.setAttribute('opacity', String(cast.line));
			result.push(head);
			const box = visioPathBox(arrow.path, composeVisioTransform(place, at));
			reaches(part, box && padVisioBox(box, arrow.filled ? 0 : (style.lineWidth * unit) / 2));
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
	if (glow && !ownShadow?.inner && !glowsWhole(shape)) {
		const halo = inGroup ? memberGlow(context, drawn, color) : [glow.draw(color)];
		result.unshift(...halo);
		if (halo.length && part.box) part.box = padVisioBox(part.box, style.glow?.size ?? 0);
	}
	// With a turn of the whole copy, pictures get it below.
	const plane = turn ? undefined : planeOf(shape, context, inGroup);
	const at = plane ? composeVisioTransform(place, readVisioTransform(plane)) : place;
	if (drawn.pictureShadow && !overspent(context, 1)) {
		const path = svgElement('path');
		setAttributes(path, {
			d: drawn.pictureShadow,
			fill: color,
			opacity: shape.image?.opacity ?? 1,
		});
		result.push(path);
		reaches(part, visioPathBox(drawn.pictureShadow, place));
	}
	for (const picture of drawn.pictures?.() ?? []) {
		result.push(...inPlane(repeated(picture, context), plane));
		reaches(part, visioPathBox(noted(picture)?.frame?.() ?? '', at));
	}
	part.nodes = result;
	// Its own shadow is drawn inside the wrapper that turns the shape; a copy brings its own.
	if (!turn || !result.length) return part;
	const wrapper = svgElement('g');
	wrapper.setAttribute('transform', turn);
	wrapper.append(...result);
	part.nodes = [wrapper];
	return part;
}

/** Where a shape's own outline is, seen from inside or from outside the wrapper that turns it. */
function ownBox(shape: VisioShape, context: ShadowContext, inside = false): VisioBox {
	const { bounds, turned } = context.drawn.get(shape) ?? {};
	const box = shapeBox(shape, bounds);
	if (!turned || bounds || inside) return box;
	const turn = turned.getAttribute('transform')!.slice('matrix('.length, -1);
	return moveVisioBox(box, turn.split(' ').map(Number) as unknown as VisioMatrix);
}
