/**
 * Effects of all that was drawn for a shape, measured in Visio 16
 * (`src/core/visio/__fixtures__/group-effects-native.md`): the glow of a group, around all its
 * members together, and every reflection. `effect-budget.ts` limits what they may cost a page.
 */
import type { VisioMatrix, VisioShape } from 'ooxml-core/visio';
import {
	composeVisioTransform,
	invertVisioTransform,
	moveVisioBox,
	padVisioBox,
	planeMatrix,
	type Scene,
	type VisioBox,
	admitEffect,
	effectArea,
	roomForCopies,
	spentAgain,
	type Spent,
} from 'ooxml-core/visio/ui';
import { drawnBoxes } from './render-boxes';
import {
	append,
	applyFilter,
	bounds,
	effectGroup,
	FAINTEST,
	FILTER_UNITS,
	GLOW,
	glowsWhole,
	scale,
	setAttributes,
} from './render-effects';
import type { ShadowContext } from './render-shadow';
import { note, repeat, Silhouette } from './render-silhouette';
import { matrix, safeColor, svgElement, uniqueId } from './render-svg';

/** Puts drawn nodes into a group that `copyOf` can refer to. */
function gather(nodes: readonly Element[]): SVGGElement {
	const group = svgElement('g');
	group.id = uniqueId('visio-drawn');
	nodes[0]!.before(group);
	group.append(...nodes);
	return group;
}
const sizeOf = ([left, bottom, right, top]: VisioBox) => (right - left) * (top - bottom) || 1;
/** How much more a filter may paint in the plane of a turned group than on the page. */
const MAX_LARGER = 6;
const drawnNodes = (group: SVGGElement) =>
	[...group.children].filter(({ localName }) => localName !== 'title' && localName !== 'desc');

/**
 * The glow of a group, beneath all it draws: the silhouette of its own geometry and its members,
 * with their text, pictures, shadows and own effects, in one colour and blurred. Only the group's own
 * text has none. A picture glows the same way, around what is opaque in it. The glow of a group turned
 * in 3-D is turned with it, and thinner.
 */
export function renderGroupGlow(
	shape: VisioShape,
	group: SVGGElement,
	world: VisioMatrix,
	context: ShadowContext,
	scene?: Scene,
): void {
	const { glow } = shape.style;
	const nodes = glow && glowsWhole(shape) ? drawnNodes(group) : [];
	const inverse = invertVisioTransform(world);
	const { painted } = nodes.length ? drawnBoxes(shape, world, context.drawn) : {};
	if (!glow || !painted || !inverse) return;
	let box = moveVisioBox(painted, inverse);
	const plane = scene && planeMatrix(shape, scene);
	const flat = plane && invertVisioTransform(plane);
	const larger = flat ? (sizeOf(moveVisioBox(box, flat)) * scale(plane) ** 2) / sizeOf(box) : 1;
	// Nearly edge-on, its plane is too large to paint a glow in.
	const turned = larger < MAX_LARGER ? flat : undefined;
	if (turned) box = moveVisioBox(box, turned);
	const drawn = context.drawn.get(shape)!;
	const size = glow.size / scale(world);
	const skipped = drawn.text ? [drawn.text] : [];
	const silhouette = new Silhouette(context, roomForCopies(context), skipped);
	const spread = (scene ? GLOW.turned : GLOW.spread) * size;
	for (const node of nodes) silhouette.add(node, spread, turned);
	const { outline } = silhouette;
	if (!outline.hasChildNodes()) return;
	// The room for the glow is in the box already.
	const area =
		effectArea(context, padVisioBox(painted, -glow.size), glow.size, turned ? larger : 1) +
		silhouette.detail;
	if (!admitEffect(context, { nodes: silhouette.nodes, area })) return;
	outline.id = uniqueId('visio-outline');
	const draw = (
		color: string,
		shown: Element = note(repeat(outline.id, context.static), { repeats: outline }),
	) => {
		const filter = append(context.defs, 'filter', {
			id: uniqueId('visio-group-glow'),
			'color-interpolation-filters': 'sRGB',
		});
		bounds(filter, box, 0);
		append(filter, 'feGaussianBlur', { stdDeviation: GLOW.blur * size, result: 'halo' });
		append(filter, 'feFlood', { 'flood-color': color });
		append(filter, 'feComposite', { in2: 'halo', operator: 'in' });
		const halo = effectGroup('glow');
		halo.setAttribute('opacity', String(glow.opacity));
		halo.append(shown);
		if (turned) halo.setAttribute('transform', matrix(plane!));
		applyFilter(halo, filter);
		return note(halo, { reach: FAINTEST * GLOW.blur * size * FILTER_UNITS, surrounds: [...nodes] });
	};
	drawn.glow = { draw, area };
	// Under the group's own text too, wherever that lies.
	nodes[0]!.before(draw(safeColor(glow.color, '#000000'), outline));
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
	context: ShadowContext,
	before: Spent,
): void {
	const { reflection } = shape.style;
	const nodes = reflection ? drawnNodes(group) : [];
	const inverse = invertVisioTransform(world);
	const { outline, painted } = nodes.length ? drawnBoxes(shape, world, context.drawn) : {};
	if (!reflection || !outline || !painted || !inverse) return;
	const { distance, size, opacity, blur } = reflection;
	const line = outline[1] - distance / 2;
	const length = Math.max((outline[3] - line) * size, 1e-6);
	const room = blur * 3;
	const { defs } = context;
	const id = uniqueId('visio-reflection');
	const area = {
		x: painted[0] - room,
		y: line - length,
		width: painted[2] - painted[0] + room * 2,
		height: length + room,
	};
	const band: VisioBox = [area.x, area.y, area.x + area.width, area.y + area.height];
	const cost = effectArea(context, band, blur);
	if (!admitEffect(context, spentAgain(context, before, cost))) return;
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
	const filter = blur > 0 && append(defs, 'filter', { id: `${id}-blur` });
	if (filter) {
		bounds(filter, [area.x, area.y - room, area.x + area.width, line + room], 0);
		append(filter, 'feGaussianBlur', { stdDeviation: blur / 3 });
	}
	const upsideDown = composeVisioTransform([1, 0, 0, -1, 0, 2 * line], world);
	const draw = (drawn: Element) => {
		// In page inches from here on, and back into the shape's own for the copy.
		const mirror = effectGroup('reflection');
		setAttributes(mirror, { transform: matrix(inverse), mask: `url(#${id})` });
		mirror.style.setProperty('--visio-hit', 'none');
		note(mirror, { band });
		const content = append(mirror, 'g', {});
		append(content, 'g', { transform: matrix(upsideDown) }).append(
			note(repeat(drawn.id, context.static), { repeats: drawn }),
		);
		if (filter) {
			applyFilter(content, filter);
			note(content, { reach: ((2 * blur) / 3) * FILTER_UNITS });
		}
		return mirror;
	};
	context.drawn.get(shape)!.mirror = { draw, area: cost };
	const drawn = gather(nodes);
	drawn.before(draw(drawn));
}
