import {
	composeVisioTransform,
	inchesPerUnit,
	joinVisioBoxes,
	moveVisioBox,
	readVisioTransform,
	solidRender,
	visioConvergence,
	visioSolidParts,
	visioSolids,
	type Scene,
	type SolidBudget,
	type SolidParts,
	type SolidPath,
	type SolidRender,
	type VisioBox,
} from 'ooxml-core/visio/ui';
import type { VisioMatrix, VisioShape } from 'ooxml-core/visio';
import { append, effectGroup } from './render-effects';
import { noted, repeat } from './render-silhouette';
import type { RenderResources } from './render-resources';
import { matrix, svgElement, uniqueId } from './render-svg';

/** The layers of a shape in 3-D, and the paint of its own paths in its light. */
export interface DrawnSolid extends SolidParts {
	/** The contour and the walls: under the shape, or over it when it is seen from behind. */
	body?: SVGGElement;
}

interface SolidContext {
	solids: SolidBudget;
	warnings: Set<string>;
	defs: SVGDefsElement;
}

function drawPaths(
	group: SVGGElement,
	paths: readonly SolidPath[],
	defs: SVGDefsElement,
	paints: { fill?: string; line?: string } = {},
): SVGGElement {
	for (const { d, fill, shade, opacity, stroke, hollow, joined } of paths) {
		let paint = fill === 'fill' || fill === 'line' ? (paints[fill] ?? 'none') : fill;
		if (shade) {
			const { from, to, colors } = shade;
			const gradient = append(defs, 'linearGradient', {
				id: uniqueId('visio-shade'),
				gradientUnits: 'userSpaceOnUse',
				x1: from.x,
				y1: from.y,
				x2: to.x,
				y2: to.y,
			});
			for (const [offset, color] of colors.entries())
				append(gradient, 'stop', { offset, 'stop-color': color });
			paint = `url(#${gradient.id})`;
		}
		append(group, 'path', {
			d,
			fill: hollow ? 'none' : paint,
			'fill-rule': joined ? 'nonzero' : 'evenodd',
			'fill-opacity': opacity,
			stroke: stroke ? paint : 'none',
			...(stroke && {
				'stroke-width': stroke,
				'stroke-linejoin': 'round',
				...(hollow && { 'stroke-linecap': 'round' }),
			}),
		});
	}
	return group;
}
/**
 * What a shape with a bevel, a light or a depth is drawn with (`solid-parts.ts`), or undefined for a
 * flat one. Loaded with the first drawing that needs 3-D painting.
 */
export function drawSolid(
	shape: VisioShape,
	solid: SolidRender | undefined,
	world: VisioMatrix,
	context: SolidContext,
): DrawnSolid | undefined {
	const { solids: budget, warnings, defs } = context;
	const parts = visioSolidParts(shape, solid, solid?.unit ?? inchesPerUnit(world), budget);
	if (!parts) return undefined;
	for (const notice of visioSolids()!.solidNotices(budget)) warnings.add(notice);
	const drawn: DrawnSolid = parts;
	const { contour, walls, away } = parts;
	if (contour.length || walls.length) {
		const body = effectGroup('solid');
		body.dataset.solid = away ? 'over' : '';
		if (contour.length) body.append(drawPaths(effectGroup('contour'), contour, defs));
		if (walls.length) body.append(drawPaths(effectGroup('extrusion'), walls, defs));
		drawn.body = body;
	}
	return drawn;
}

/** Only the body seen through a translucent panel. Labels, interaction and effects stay on the shape. */
export function drawBehind(
	shape: VisioShape,
	parent: VisioMatrix,
	view: Scene,
	context: SolidContext & { resources: RenderResources },
): SVGGElement | undefined {
	const world = composeVisioTransform(parent, shape.transform);
	const parts = drawSolid(shape, solidRender(shape, world, view), world, context);
	if (!parts?.hidden || !parts.layers[0]?.picture?.whole) return;
	const layers = drawLayers(parts, 'none', 'none', context);
	if (!layers) return;
	const group = effectGroup('solid');
	group.setAttribute('transform', matrix(shape.transform));
	if (parts.body) group.append(parts.body);
	group.append(layers);
	return group;
}

/** The solids of a shape from its fill up, in the paint of the shape. */
export function drawLayers(
	{ layers }: Pick<DrawnSolid, 'layers'>,
	fill: string,
	line: string,
	{ defs, resources }: { defs: SVGDefsElement; resources: RenderResources },
): SVGGElement | undefined {
	const group = effectGroup('bevel');
	for (const { base, picture, frame } of layers) {
		drawPaths(group, base, defs, { fill, line });
		if (picture) {
			const { x, y, width, height, href } = picture;
			const image = append(group, resources.portable ? 'use' : 'image', {
				width,
				height,
				preserveAspectRatio: 'none',
				// The rows of a picture run downwards, and the shape counts upwards.
				transform: `matrix(1 0 0 -1 ${x} ${y + height})`,
			});
			if (resources.portable)
				image.setAttributeNS(
					'http://www.w3.org/1999/xlink',
					'xlink:href',
					resources.bevelUrl(href),
				);
			else image.setAttribute('href', href);
		}
		drawPaths(group, frame, defs);
	}
	return group.childElementCount ? group : undefined;
}

/**
 * Shows the text and pictures in `flat` with the convergence of a perspective: again and again, each
 * time in one triangle of it. What was drawn stays where it was for the pointer, a search and a
 * screen reader, but is not seen. Without room for the triangles the one matrix has to do.
 */
export function converge(
	shape: VisioShape,
	solid: SolidRender,
	flat: SVGElement,
	text: SVGGElement | undefined,
	context: { solids: SolidBudget; defs: SVGDefsElement; static: boolean },
): void {
	const drawn = [...flat.children].filter((node) => !node.hasAttribute('data-text-hit'));
	if (!drawn.length || !solid.projection.perspective) return;
	let box: VisioBox | undefined;
	if (drawn.some((node) => node !== text)) box = [0, 0, shape.width, shape.height];
	if (text) {
		const { transform, width, height } = shape.text;
		box = joinVisioBoxes(box, moveVisioBox([0, 0, width, height], transform));
		const block = noted(text)?.block;
		if (block) {
			const place = readVisioTransform(text.getAttribute('transform'));
			box = joinVisioBoxes(box, moveVisioBox(block, place));
		}
	}
	const cells = visioConvergence(solid, box!, context.static);
	const each = drawn.reduce((sum, node) => sum + node.querySelectorAll('*').length + 1, 4);
	if (!cells || cells.length * each > context.solids.paths) {
		// A PDF says that it is simplified.
		flat.dataset.solid3d = '';
		return;
	}
	context.solids.paths -= cells.length * each;
	// Letters snapped to pixels would be torn where two triangles meet.
	const content = append(flat, 'g', {
		id: uniqueId('visio-drawn'),
		'text-rendering': 'geometricPrecision',
	});
	content.append(...drawn);
	flat.setAttribute('opacity', '0');
	const shown = svgElement('g');
	shown.dataset.converging = '';
	shown.setAttribute('aria-hidden', 'true');
	shown.setAttribute('pointer-events', 'none');
	shown.style.isolation = 'isolate';
	for (const { clip, matrix } of cells) {
		const area = append(context.defs, 'clipPath', { id: uniqueId('visio-converge') });
		append(area, 'path', { d: clip });
		const cell = append(shown, 'g', {
			transform: `matrix(${matrix.join(' ')})`,
			'clip-path': `url(#${area.id})`,
		});
		// Two halves of a pixel add up to a whole one, so no seam shows.
		if (!context.static) cell.style.mixBlendMode = 'plus-lighter';
		cell.append(repeat(content.id, context.static));
	}
	flat.after(shown);
}
