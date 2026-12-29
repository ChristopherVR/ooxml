import { visioArrowPlacement, type VisioMatrix, type VisioShape } from 'ooxml-core/visio';
import {
	closedOutline,
	visioSolids,
	joinVisioBoxes,
	moveVisioBox,
	padVisioBox,
	VISIO_IDENTITY_TRANSFORM,
	visioPathBox,
	type VisioBox,
	admitEffect,
	effectArea,
	type EffectBudget,
	type SolidRender,
	shapeBox,
} from 'ooxml-core/visio/ui';
import type { ArrowGlyph } from './arrowheads';
import { note } from './render-silhouette';
import { matrix, svgElement, uniqueId } from './render-svg';

/**
 * Glow and soft edges as Visio 16 paints them, in shares of GlowSize and SoftEdgesSize. Fitted to the
 * opacity across the edge in its PNG exports (`scripts/office/visio/record-visio-glow.ps1`, sizes 1
 * to 40 pt at 300 and 600 dpi): the silhouette is widened or shrunk, then blurred.
 */
export const GLOW = { spread: 0.45, blur: 1 / 6, turned: 0.37 };
/** Deviations of a blur until less than one part in 255 is left, which a glow around it still sees. */
export const FAINTEST = 2.65;
const SOFT = { shrink: 0.86, blur: 1 / 3 };

/** The shape's box in local inches with every outline drawn outside it (a bulging arc). */
const outlineBox = (shape: VisioShape, paths: readonly SVGPathElement[]): VisioBox =>
	paths.reduce<VisioBox>((box, path) => {
		const own = visioPathBox(path.getAttribute('d') ?? '', VISIO_IDENTITY_TRANSFORM);
		return own ? joinVisioBoxes(box, own) : box;
	}, shapeBox(shape));
export function setAttributes(node: Element, attributes: Record<string, string | number>): void {
	for (const [name, value] of Object.entries(attributes)) node.setAttribute(name, String(value));
}
/** Filter bounds in the shape's local inches, padded by `pad`. */
export function bounds(filter: SVGFilterElement, box: VisioBox, pad: number): void {
	setAttributes(filter, {
		filterUnits: 'userSpaceOnUse',
		x: box[0] - pad,
		y: box[1] - pad,
		width: box[2] - box[0] + pad * 2,
		height: box[3] - box[1] + pad * 2,
	});
}
/** How far strokes and arrowheads reach beyond the outlines. */
const strokeReach = (shape: VisioShape, arrows: Arrows): number =>
	shape.style.lineWidth +
	Math.max(
		0,
		...[...arrows.values()]
			.flat()
			.flatMap(({ path }) => visioPathBox(path, VISIO_IDENTITY_TRANSFORM) ?? [])
			.map(Math.abs),
	);
/** The arrowheads drawn on each outline. */
type Arrows = ReadonlyMap<SVGPathElement, readonly ArrowGlyph[]>;
/** Adds a node with its attributes to `parent`. */
export function append<K extends keyof SVGElementTagNameMap>(
	parent: Element,
	name: K,
	attributes: Record<string, string | number>,
): SVGElementTagNameMap[K] {
	const node = svgElement(name);
	setAttributes(node, attributes);
	parent.append(node);
	return node;
}
/**
 * WebKit rounds what a filter on a group takes in down to whole units, and one is an inch here: it
 * leaves out members, or all of a small group. So such a filter counts in parts of an inch, a power
 * of two for the numbers to stay exact.
 */
export const FILTER_UNITS = 128;
const IN_UNITS = ['x', 'y', 'width', 'height', 'stdDeviation', 'radius', 'dx', 'dy'];
const enlarged = new WeakMap<SVGFilterElement, SVGFilterElement>();
/** The filter in the units of a group, once for all groups; `shared` with an outline as it is. */
function enlarge(filter: SVGFilterElement, shared: boolean): SVGFilterElement {
	const known = enlarged.get(filter);
	if (known) return known;
	const used = shared ? (filter.cloneNode(true) as SVGFilterElement) : filter;
	enlarged.set(filter, used);
	for (const part of [used, ...used.children])
		for (const name of IN_UNITS) {
			const value = part.getAttribute(name);
			if (value) part.setAttribute(name, String(Number(value) * FILTER_UNITS));
		}
	if (shared) {
		used.id = uniqueId('visio-soft-edges');
		filter.after(used);
	}
	return used;
}
const both = (by: number) => `scale(${by} ${by})`;
/** Paints a node, complete with what it holds and its transform, through a filter. */
export function applyFilter(node: Element, filter: SVGFilterElement, shared = false): void {
	const group = node.localName === 'g';
	if (group) {
		const content = [...node.childNodes];
		append(node, 'g', { transform: both(FILTER_UNITS) }).append(...content);
		const place = node.getAttribute('transform') ?? '';
		node.setAttribute('transform', `${place} ${both(1 / FILTER_UNITS)}`.trim());
	}
	node.setAttribute('filter', `url(#${(group ? enlarge(filter, shared) : filter).id})`);
}
/** The local scale of the shape's world transform, to keep effect sizes in page inches. */
export const scale = (world: VisioMatrix) =>
	Math.sqrt(Math.abs(world[0] * world[3] - world[1] * world[2])) || 1;
/** Whether a fill or line shows at all: Visio gives a fully transparent one no glow. */
const painted = (path: SVGPathElement, name: 'fill' | 'stroke') =>
	(path.getAttribute(name) ?? 'none') !== 'none' &&
	Number(path.getAttribute(`${name}-opacity`) ?? 1) > 0.001;

/** A stroke that widens an outline by `spread` with round corners. */
export const wideStroke = (stroke: string, width: number, spread: number) => ({
	stroke,
	'stroke-width': width + spread * 2,
	'stroke-linejoin': 'round',
	'stroke-linecap': 'round',
});

/**
 * The silhouette of outlines in one colour, widened by `spread` on every side: wider strokes with
 * round joins and caps, which give the rounded corners Visio paints.
 */
export function glowOutlines(
	{ paths, arrows: heads }: { paths: readonly SVGPathElement[]; arrows: Arrows },
	color: string,
	spread: number,
	budget: { cut: number },
): SVGPathElement[] {
	const out: SVGPathElement[] = [];
	const add = (d: string, fill: boolean, width: number, transform?: VisioMatrix, look = {}) => {
		const path = svgElement('path');
		if (transform) path.setAttribute('transform', matrix(transform));
		setAttributes(path, {
			d,
			fill: fill ? color : 'none',
			...wideStroke(color, width, spread),
			...look,
		});
		out.push(path);
	};
	for (const path of paths) {
		const fill = painted(path, 'fill');
		const stroked = painted(path, 'stroke');
		const arrows = heads.get(path) ?? [];
		if (!stroked && !fill && !arrows.length) continue;
		const d = path.getAttribute('d') ?? '';
		const width = stroked ? Number(path.getAttribute('stroke-width')) || 0 : 0;
		const outline = fill ? closedOutline(d) : d;
		// Visio's glow goes round the whole fill, also where an open or dashed outline has no line.
		const apart = stroked && (outline !== d || path.hasAttribute('stroke-dasharray'));
		if (fill) {
			const rule = path.getAttribute('fill-rule') ?? 'nonzero';
			// A line shows on edges that have the same fill on both sides, and so does its glow.
			const edges =
				rule === 'evenodd' && (apart || !stroked) ? visioSolids()?.singleEdges(outline) : undefined;
			add(outline, true, apart ? 0 : width, undefined, {
				'fill-rule': rule,
				...(edges !== undefined && { stroke: 'none' }),
			});
			if (edges) add(edges, false, 0);
		}
		if (!fill || apart) {
			// Each blunt end is widened itself, those of dashes too.
			const lines = visioSolids()?.glowLines(path, width, budget) ?? [{ d, width }];
			for (const line of lines) add(line.d, false, line.width, undefined, line.look);
		}
		for (const arrow of arrows) {
			const place = visioArrowPlacement(d, arrow.side, arrow.setback);
			if (place) add(arrow.path, arrow.filled, arrow.filled ? 0 : width, place);
		}
	}
	return out;
}

/** A glow, drawn again in another colour for the shadow it casts, and what its filter costs. */
export interface Halo {
	draw: (color: string) => SVGGElement;
	area: number;
}

/** Whether a shape glows around all it draws (a group, a picture) and not around its outlines. */
export const glowsWhole = ({ kind }: VisioShape): boolean => kind === 'group' || kind === 'foreign';

/** An empty group for what an effect paints. It takes no pointer and is not read aloud. */
export function effectGroup(
	name: 'glow' | 'reflection' | 'shadow' | 'bevel' | 'solid' | 'extrusion' | 'contour',
): SVGGElement {
	const group = svgElement('g');
	group.dataset[name] = '';
	setAttributes(group, { 'pointer-events': 'none', 'aria-hidden': 'true' });
	return group;
}

/**
 * Glow: the shape's silhouette (with its arrowheads) in the glow colour, widened and blurred, drawn
 * beneath the shape. Soft edges: the shape's geometry masked by its own shrunk, blurred silhouette.
 * The glow of a group and every reflection repeat what was drawn (`render-copies.ts`).
 */
export function renderShapeEffects(
	shape: VisioShape,
	paths: readonly SVGPathElement[],
	defs: SVGDefsElement,
	world: VisioMatrix,
	arrows: Arrows,
	budget: EffectBudget,
	solid?: SolidRender,
): { glow?: Halo; geometryFilter?: SVGFilterElement } {
	// Visio 16 leaves out the soft edges of a solid that is seen by a camera.
	const softEdges = solid?.behind ? 0 : shape.style.softEdges;
	const glow = glowsWhole(shape) ? undefined : shape.style.glow;
	if (!paths.length || !(glow || softEdges)) return {};
	const unit = scale(world);
	const box = outlineBox(shape, paths);
	const reach = strokeReach(shape, arrows);
	const result: ReturnType<typeof renderShapeEffects> = {};
	if (glow) {
		const size = glow.size / unit;
		const spread = GLOW.spread * size,
			sigma = GLOW.blur * size;
		const filter = svgElement('filter');
		filter.id = uniqueId('visio-glow');
		append(filter, 'feGaussianBlur', { stdDeviation: sigma });
		// The outlines as they lie in the plane that the glow is turned with.
		const plane = solid && visioSolids()?.glowPlane(shape, solid, paths, arrows);
		const own = plane ?? { paths, arrows };
		const room = outlineBox(shape, own.paths);
		const padded = padVisioBox(room, spread + sigma * 3 + reach);
		bounds(filter, plane?.room(padded) ?? padded, 0);
		const outlines = (color: string) => {
			const lines = glowOutlines(own, color, spread, budget);
			return plane?.turn(lines, budget) ?? lines;
		};
		const draw = (color: string) => {
			const group = effectGroup('glow');
			group.setAttribute('opacity', String(glow.opacity));
			group.append(...outlines(color));
			if (plane) group.setAttribute('transform', matrix(plane.matrix));
			applyFilter(group, filter);
			return note(group, { reach: FAINTEST * sigma * FILTER_UNITS, surrounds: paths });
		};
		const area = effectArea(budget, moveVisioBox(padVisioBox(room, reach), world), glow.size);
		if (outlines('#000000').length && admitEffect(budget, { area })) {
			defs.append(filter);
			result.glow = { draw, area };
		}
	}
	if (!softEdges) return result;
	const radius = softEdges / unit;
	const filter = svgElement('filter');
	filter.id = uniqueId('visio-soft-edges');
	bounds(filter, box, reach);
	// The mask is the opaque silhouette: a see-through fill keeps its own opacity inside it.
	const seen = [shape.style.fillOpacity, shape.style.lineOpacity].filter((value) => value > 0.001);
	const opacity = Math.min(1, ...seen);
	if (opacity < 1) {
		const solid = append(filter, 'feComponentTransfer', { in: 'SourceAlpha', result: 'solid' });
		append(solid, 'feFuncA', { type: 'linear', slope: 1 / opacity });
	}
	append(filter, 'feMorphology', {
		in: opacity < 1 ? 'solid' : 'SourceAlpha',
		operator: 'erode',
		radius: radius * SOFT.shrink,
		result: 'inner',
	});
	append(filter, 'feGaussianBlur', {
		in: 'inner',
		stdDeviation: radius * SOFT.blur,
		result: 'edge',
	});
	append(filter, 'feComposite', { in: 'SourceGraphic', in2: 'edge', operator: 'in' });
	defs.append(filter);
	return { ...result, geometryFilter: filter };
}
