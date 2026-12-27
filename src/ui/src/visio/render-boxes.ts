import type { VisioMatrix, VisioShape } from 'ooxml-core/visio';
import {
	composeVisioTransform,
	joinVisioBoxes,
	moveVisioBox,
	padVisioBox,
	shapeBox,
	visioPathBox,
	visioTextRoom,
	type SolidRender,
	type VisioBox,
} from 'ooxml-core/visio/ui';
import type { Halo } from './render-effects';

/** What was drawn for a shape, for the effects that repeat it. */
export interface Drawn {
	paths: SVGPathElement[];
	/** Those of a custom line pattern, whose fills are as strong as the line. */
	line?: Set<SVGPathElement>;
	/** A group its layers hide is not shown; it only places members that are. */
	shown: boolean;
	/** The wrapper that turned the shape in 3-D and where a projected outline can reach. */
	turned?: SVGGElement;
	bounds?: SolidRender['bounds'] | undefined;
	/** How far the arrowheads reach beyond the outline. */
	reach?: number;
	text?: SVGElement;
	glow?: Halo;
	/** The filter that softens its edges, for the shadow too. */
	soft?: SVGFilterElement;
	/** Mirrors what it casts in the shadow of a group; what that costs in square inches. */
	mirror?: { draw: (shown: Element) => SVGGElement; area: number };
	boxes?: DrawnBoxes;
}
export type DrawnShapes = Map<VisioShape, Drawn>;

/** Boxes on the page, in inches with y up. */
interface DrawnBoxes {
	/**
	 * The outlines with half the line's width and the arrowheads, painted or not: Visio mirrors a
	 * reflection about its bottom edge. Text, shadows and glows do not count.
	 */
	outline?: VisioBox | undefined;
	/** All that is painted, effects included. Only the room for filters and masks depends on it. */
	painted?: VisioBox | undefined;
}

/** The boxes of a shape that was drawn, with its members. Each shape is measured once. */
export function drawnBoxes(shape: VisioShape, world: VisioMatrix, all: DrawnShapes): DrawnBoxes {
	const drawn = all.get(shape);
	if (!drawn) return {};
	if (drawn.boxes) return drawn.boxes;
	const { style, geometry } = shape;
	let outline: VisioBox | undefined, painted: VisioBox | undefined;
	if (drawn.shown) {
		const { bounds } = drawn;
		const box = shapeBox(shape, bounds);
		if (bounds || (!geometry.length && shape.kind === 'foreign'))
			outline = moveVisioBox(box, world);
		else
			for (const { path } of geometry) {
				const own = visioPathBox(path, world);
				if (own) outline = joinVisioBoxes(outline, own);
			}
		outline &&= padVisioBox(outline, style.lineWidth / 2 + (drawn.reach ?? 0));
		painted = joinVisioBoxes(outline, moveVisioBox(box, world));
		const text = visioTextRoom(shape, world);
		if (text) painted = joinVisioBoxes(painted, text);
	}
	for (const child of shape.children) {
		const inner = drawnBoxes(child, composeVisioTransform(world, child.transform), all);
		if (inner.outline) outline = joinVisioBoxes(outline, inner.outline);
		if (inner.painted) painted = joinVisioBoxes(painted, inner.painted);
	}
	const { glow, shadow, reflection } = style;
	if (painted && drawn.shown) {
		if (glow) painted = padVisioBox(painted, glow.size);
		if (shadow)
			painted = joinVisioBoxes(
				painted,
				moveVisioBox(padVisioBox(painted, shadow.blur * 3), [
					...[1, 0, 0, 1],
					...[shadow.offsetX, shadow.offsetY],
				] as unknown as VisioMatrix),
			);
		if (reflection && outline) {
			// As far below the outline as it reaches above.
			const low = 2 * outline[1] - outline[3] - reflection.distance - reflection.blur * 3;
			painted = joinVisioBoxes(painted, [painted[0], low, painted[2], low]);
		}
	}
	return (drawn.boxes = { outline, painted });
}
