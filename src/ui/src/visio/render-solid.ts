import { closedOutline, visioFillOutline, type SolidRender } from 'ooxml-core/visio/ui';
import { extrudePaths, extrusionPathData, shadeColor, type VisioShape } from 'ooxml-core/visio';
import { svgElement } from './render-svg';

/** The most paths of the solids of a page, beside its other nodes: their depth never costs a flat shape. */
const MAX_SOLID_PATHS = 50_000;

/** What the inner walls of the solids of a page may still cost (`extrusion-walls.ts`). */
export type WallBudget = NonNullable<Parameters<typeof extrudePaths>[4]>;

const layer = (name: 'extrusion' | 'contour'): SVGGElement => {
	const group = svgElement('g');
	group.dataset[name] = '';
	group.setAttribute('pointer-events', 'none');
	group.setAttribute('aria-hidden', 'true');
	return group;
};
const polygon = (d: string, fill: string, stroke?: { color: string; width: number }) => {
	const path = svgElement('path');
	path.setAttribute('d', d);
	path.setAttribute('fill', fill);
	path.setAttribute('fill-rule', 'evenodd');
	if (stroke) {
		path.setAttribute('stroke', stroke.color);
		path.setAttribute('stroke-width', String(stroke.width));
		path.setAttribute('stroke-linejoin', 'round');
	} else path.setAttribute('stroke', 'none');
	return path;
};

/**
 * The extrusion (back outline, then side faces far to near) and the contour (the extruded outline
 * widened by the contour size, drawn first so only its outer part shows), as one group to put
 * under the shape's own paths, or over them (`data-solid="over"`) when the shape faces away: Visio
 * closes the back with the darkened fill, and leaves it open in front, where the inner sides show
 * through a front that is clear or not filled. A page without room for all its paths gets none of it.
 */
export function renderSolid(
	shape: VisioShape,
	solid: SolidRender,
	projectedPaths: readonly string[],
	context: { solids: number; warnings: Set<string>; walls: WallBudget },
): SVGGElement | undefined {
	const { extrusion, contour } = shape.style;
	if (!extrusion && !contour) return undefined;
	const filled = shape.geometry
		.filter((geometry) => geometry.fill)
		.map((geometry) => closedOutline(visioFillOutline(geometry.path)));
	const away = solid.projection.eye.z < 0;
	const { fill, fillOpacity } = shape.style;
	const faces = extrusion
		? extrudePaths(
				filled,
				solid.projection,
				extrusion.depth / solid.unit,
				fill === 'none' ? -1 : fillOpacity < 1 ? 1 : 0,
				context.walls,
			)
		: undefined;
	const sides = faces ? faces.sides.length + 1 : 0;
	const count = (contour ? projectedPaths.length + sides : 0) + sides;
	if (context.solids + count > MAX_SOLID_PATHS) {
		context.warnings.add(
			'The depth or contour of some 3-D shapes was omitted because it exceeds the safe drawing limit.',
		);
		return undefined;
	}
	context.solids += count;
	if (context.walls.short)
		context.warnings.add(
			'The inner walls of holes in some 3-D shapes may be missing because they exceed the safe drawing limit.',
		);
	const group = svgElement('g');
	group.dataset.solid = away && faces ? 'over' : '';
	group.setAttribute('pointer-events', 'none');
	group.setAttribute('aria-hidden', 'true');
	if (contour) {
		const outline = layer('contour');
		const stroke = { color: contour.color, width: (2 * contour.size) / solid.unit };
		for (const d of projectedPaths) outline.append(polygon(d, contour.color, stroke));
		if (faces) {
			if (faces.back.length)
				outline.append(polygon(extrusionPathData(faces.back), contour.color, stroke));
			for (const face of faces.sides)
				outline.append(polygon(extrusionPathData([face.points]), contour.color, stroke));
		}
		group.append(outline);
	}
	if (extrusion && faces) {
		const solidGroup = layer('extrusion');
		for (const face of faces.sides)
			solidGroup.append(
				polygon(
					extrusionPathData([face.points]),
					shadeColor(extrusion.color, face.shade),
					// A hairline in the face colour closes the seams between adjacent faces.
					{ color: shadeColor(extrusion.color, face.shade), width: 0.5 / (solid.unit * 96) },
				),
			);
		if (away && faces.back.length && fill !== 'none') {
			const back = polygon(extrusionPathData(faces.back), shadeColor(fill, 0.77));
			back.setAttribute('fill-opacity', String(fillOpacity));
			solidGroup.append(back);
		}
		group.append(solidGroup);
	}
	return group.childElementCount ? group : undefined;
}
