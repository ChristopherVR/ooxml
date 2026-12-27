import type { VisioMatrix, VisioShape } from 'ooxml-core/visio';
import {
	composeVisioTransform,
	invertVisioTransform,
	moveVisioBox,
	padVisioBox,
} from 'ooxml-core/visio/ui';
import { drawnBoxes } from './render-boxes';
import {
	append,
	bounds,
	effectGroup,
	GLOW,
	glowsWhole,
	scale,
	setAttributes,
} from './render-effects';
import type { ShadowContext } from './render-shadow';
import { matrix, safeColor, svgElement } from './render-svg';

/**
 * Effects that repeat what was drawn, measured in Visio 16
 * (`src/core/visio/__fixtures__/group-effects-native.md`): the glow of a group, around all its
 * members together, and every reflection. They reuse the drawing by reference, so its text is in the
 * page once. A copy that holds copies doubles what the browser paints, which these limits bound.
 */
const MAX_COPIED = 20_000;
/** What the filter of a glow counts for, in nodes: about 600 glowing groups fit a page. */
const GLOW_NODES = 25;
const MAX_NESTED = 4;

export interface CopyContext extends ShadowContext {
	nodes: number;
	/** Nodes painted again for the copies. */
	copied: number;
	static: boolean;
}
/** Everything painted so far, copies included. */
export const drawnSoFar = (context: CopyContext): number =>
	context.nodes + context.copied + context.castCost;

let copyId = 0;

/** Counts a copy of all a shape draws. False once that is too much for the page. */
function admit(shape: VisioShape, context: CopyContext, before: number, extra = 0): boolean {
	const drawn = context.drawn.get(shape)!;
	const cost = drawnSoFar(context) - before + extra;
	drawn.copies ??= Math.max(
		0,
		...shape.children.map((child) => context.drawn.get(child)?.copies ?? 0),
	);
	if (drawn.copies >= MAX_NESTED || context.copied + cost > MAX_COPIED) {
		context.warnings.add(
			'Some glows and reflections were omitted because they exceed the safe drawing limit.',
		);
		return false;
	}
	drawn.copies++;
	drawn.cost = cost;
	context.copied += cost;
	return true;
}

/** Puts drawn nodes into a group that `copyOf` can refer to. */
function gather(nodes: readonly Element[]): SVGGElement {
	const group = svgElement('g');
	group.id = `visio-drawn-${++copyId}`;
	nodes[0]!.before(group);
	group.append(...nodes);
	return group;
}
function copyOf({ id }: SVGGElement, context: CopyContext): SVGUseElement {
	const copy = svgElement('use');
	if (context.static) copy.setAttributeNS('http://www.w3.org/1999/xlink', 'xlink:href', `#${id}`);
	else copy.setAttribute('href', `#${id}`);
	return copy;
}
const drawnNodes = (group: SVGGElement) =>
	[...group.children].filter(({ localName }) => localName !== 'title' && localName !== 'desc');

/** Radii of the boxes that widen an outline by nearly the same distance in every direction. */
const ROUND = [
	[0.995, 0.267],
	[0.728, 0.728],
	[0.267, 0.995],
] as const;

/**
 * The glow of a group, beneath all it draws: the silhouette of its own geometry and its members,
 * with their text, pictures, shadows and own effects. Only the group's own text has none. A picture
 * glows the same way, around what is opaque in it.
 */
export function renderGroupGlow(
	shape: VisioShape,
	group: SVGGElement,
	world: VisioMatrix,
	context: CopyContext,
	before: number,
): void {
	const { glow } = shape.style;
	const drawn = context.drawn.get(shape)!;
	const nodes = glow && glowsWhole(shape) ? drawnNodes(group) : [];
	const inverse = invertVisioTransform(world);
	const { painted } = nodes.length ? drawnBoxes(shape, world, context.drawn) : {};
	if (!glow || !painted || !inverse || !admit(shape, context, before, GLOW_NODES)) return;
	const text = nodes.indexOf(drawn.text as Element);
	const sources = [
		nodes.slice(0, text < 0 ? undefined : text),
		text < 0 ? [] : nodes.slice(text + 1),
	]
		.filter((part) => part.length)
		.map(gather);
	if (!sources.length) return;
	const size = glow.size / scale(world);
	const box = padVisioBox(moveVisioBox(painted, inverse), size);
	drawn.glow = (color) => {
		const filter = svgElement('filter');
		filter.id = `visio-group-glow-${++copyId}`;
		filter.dataset.spread = String(GLOW.spread * size);
		filter.setAttribute('color-interpolation-filters', 'sRGB');
		bounds(filter, box, 0);
		// The faintest paint counts as much as the strongest.
		const solid = append(filter, 'feComponentTransfer', { in: 'SourceAlpha', result: 'solid' });
		append(solid, 'feFuncA', { type: 'linear', slope: 255 });
		const merge = svgElement('feMerge');
		ROUND.forEach(([x, y], index) => {
			const radius = `${GLOW.spread * size * x} ${GLOW.spread * size * y}`;
			const result = `wide-${index}`;
			append(filter, 'feMorphology', { in: 'solid', operator: 'dilate', radius, result });
			append(merge, 'feMergeNode', { in: result });
		});
		filter.append(merge);
		append(filter, 'feGaussianBlur', { stdDeviation: GLOW.blur * size, result: 'halo' });
		append(filter, 'feFlood', { 'flood-color': color });
		append(filter, 'feComposite', { in2: 'halo', operator: 'in' });
		context.defs.append(filter);
		const halo = effectGroup('glow');
		setAttributes(halo, { opacity: glow.opacity, filter: `url(#${filter.id})` });
		halo.append(...sources.map((source) => copyOf(source, context)));
		return halo;
	};
	// Under the group's own text too, wherever that lies.
	const [first] = drawnNodes(group);
	first!.before(drawn.glow(safeColor(glow.color, '#000000')));
}

/**
 * A reflection, beneath all the shape draws (text, shadow, glow and members included): mirrored
 * towards the bottom of the page whichever way the shape is turned, about a line half the distance
 * below its outlines, and faded from there over its share of the mirrored height.
 */
export function renderReflection(
	shape: VisioShape,
	group: SVGGElement,
	world: VisioMatrix,
	context: CopyContext,
	before: number,
): void {
	const { reflection } = shape.style;
	const nodes = reflection ? drawnNodes(group) : [];
	const inverse = invertVisioTransform(world);
	const { outline, painted } = nodes.length ? drawnBoxes(shape, world, context.drawn) : {};
	if (!reflection || !outline || !painted || !inverse || !admit(shape, context, before)) return;
	const { distance, size, opacity, blur } = reflection;
	const line = outline[1] - distance / 2;
	const length = Math.max((outline[3] - line) * size, 1e-6);
	const room = blur * 3;
	const { defs } = context;
	const id = `visio-reflection-${++copyId}`;
	const area = {
		x: painted[0] - room,
		y: line - length,
		width: painted[2] - painted[0] + room * 2,
		height: length + room,
	};
	const units = 'userSpaceOnUse';
	const fade = {
		id: `${id}-fade`,
		gradientUnits: units,
		x1: 0,
		y1: line,
		x2: 0,
		y2: line - length,
	};
	const gradient = append(defs, 'linearGradient', fade);
	append(gradient, 'stop', { offset: 0, 'stop-color': '#ffffff', 'stop-opacity': opacity });
	append(gradient, 'stop', { offset: 1, 'stop-color': '#ffffff', 'stop-opacity': 0 });
	const mask = append(defs, 'mask', { id, maskUnits: units, maskContentUnits: units, ...area });
	append(mask, 'rect', { ...area, fill: `url(#${fade.id})` });
	// In page inches from here on, and back into the shape's own for the copy.
	const mirror = effectGroup('reflection');
	setAttributes(mirror, { transform: matrix(inverse), mask: `url(#${id})` });
	const content = append(mirror, 'g', {});
	if (blur > 0) {
		const filter = append(defs, 'filter', { id: `${id}-blur` });
		bounds(filter, [area.x, area.y - room, area.x + area.width, line + room], 0);
		append(filter, 'feGaussianBlur', { stdDeviation: blur / 3 });
		content.setAttribute('filter', `url(#${filter.id})`);
	}
	const drawn = gather(nodes);
	const upsideDown = composeVisioTransform([1, 0, 0, -1, 0, 2 * line], world);
	append(content, 'g', { transform: matrix(upsideDown) }).append(copyOf(drawn, context));
	drawn.before(mirror);
}
