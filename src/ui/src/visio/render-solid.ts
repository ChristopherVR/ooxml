import {
	inchesPerUnit,
	isTurned,
	joinVisioBoxes,
	moveVisioBox,
	readVisioTransform,
	turnMatrix,
	visioConvergence,
	visioSolidParts,
	visioSolidsReady,
	type SolidBudget,
	type SolidParts,
	type SolidPath,
	type SolidRender,
	type VisioBox,
} from 'ooxml-core/visio/ui';
import { projectionMatrix, type VisioMatrix, type VisioShape } from 'ooxml-core/visio';
import { loadSolidPainter } from './chart-painter';
import { append, effectGroup } from './render-effects';
import { noted, repeat } from './render-silhouette';
import { svgElement, uniqueId } from './render-svg';

/** The layers of a shape in 3-D, and the paint of its own paths in its light. */
export interface DrawnSolid extends SolidParts {
	/** The contour and the walls: under the shape, or over it when it is seen from behind. */
	body?: SVGGElement;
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
 * flat one. Until the code for it has loaded the shape is drawn flat and marked for the viewer.
 */
export function drawSolid(
	shape: VisioShape,
	solid: SolidRender | undefined,
	world: VisioMatrix,
	outer: SVGElement,
	context: { solids: SolidBudget; warnings: Set<string>; defs: SVGDefsElement },
): DrawnSolid | undefined {
	const { solids: budget, warnings, defs } = context;
	if ((shape.style.bevel || solid?.projection.perspective) && !visioSolidsReady()) {
		(outer as SVGGElement).dataset.solidPending = '';
		void loadSolidPainter().catch(() => undefined);
	}
	const parts = visioSolidParts(shape, solid, solid?.unit ?? inchesPerUnit(world), budget);
	if (budget.shortPaths)
		warnings.add(
			'The depth or contour of some 3-D shapes was omitted because it exceeds the safe drawing limit.',
		);
	if (budget.short)
		warnings.add(
			'The bevel of some 3-D shapes was omitted because it exceeds the safe drawing limit.',
		);
	if (budget.walls.short)
		warnings.add(
			'The inner walls of holes in some 3-D shapes may be missing because they exceed the safe drawing limit.',
		);
	if (!parts) return undefined;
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

/** The solids of a shape from its fill up, in the paint of the shape. */
export function drawLayers(
	{ layers }: DrawnSolid,
	fill: string,
	line: string,
	{ defs, static: portable }: { defs: SVGDefsElement; static: boolean },
): SVGGElement | undefined {
	const group = effectGroup('bevel');
	for (const { base, picture, frame } of layers) {
		drawPaths(group, base, defs, { fill, line });
		if (picture) {
			const { x, y, width, height, href } = picture;
			const image = append(group, 'image', {
				width,
				height,
				preserveAspectRatio: 'none',
				// The rows of a picture run downwards, and the shape counts upwards.
				transform: `matrix(1 0 0 -1 ${x} ${y + height})`,
			});
			if (portable) image.setAttributeNS('http://www.w3.org/1999/xlink', 'xlink:href', href);
			else image.setAttribute('href', href);
		}
		drawPaths(group, frame, defs);
	}
	return group.childElementCount ? group : undefined;
}

/**
 * 3-D rotation: a parallel projection of the flat shape about its centre, as a matrix on a wrapper
 * group. A shape drawn through `solidRender` has its outline projected point by point instead, and
 * only its text and pictures take a matrix, see `flatContent`. Visio's own SVG export ignores the
 * rotation, its raster export draws it.
 */
export function rotation3dWrapper(
	shape: VisioShape,
	solid: SolidRender | undefined,
	world: VisioMatrix,
): SVGGElement | undefined {
	if (!solid && !isTurned(shape)) return undefined;
	const wrapper = svgElement('g');
	wrapper.dataset.rotation3d = '';
	if (!solid) wrapper.setAttribute('transform', `matrix(${turnMatrix(shape, world).join(' ')})`);
	return wrapper;
}
/**
 * The container for text and pictures of a shape drawn from projected paths: the pinhole
 * projection of the shape's box fitted by one affine matrix (`projectionMatrix`), so the content
 * follows the perspective's overall foreshortening and shear. `converge` adds its convergence.
 */
export function flatContent(shape: VisioShape, solid: SolidRender): SVGGElement {
	const wrapper = svgElement('g');
	wrapper.dataset.solidFlat = '';
	wrapper.setAttribute(
		'transform',
		`matrix(${projectionMatrix(solid.projection, shape.width, shape.height).join(' ')})`,
	);
	return wrapper;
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
