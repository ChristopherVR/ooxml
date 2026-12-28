import { visioArrowPlacement } from '../arrow-path';
import { fillPatternPixels, fillPatternTile } from '../fill-pattern';
import type {
	VisioFillGradient,
	VisioFillPattern,
	VisioMatrix,
	VisioShadow,
	VisioShape,
	VisioStyle,
} from '../model';
import type { SolidRender } from '../scene-3d';
import { composeVisioTransform, invertVisioTransform } from './fill-pattern-transform';
import { joinVisioBoxes, moveVisioBox, padVisioBox, visioPathBox, type VisioBox } from './path-box';
import { shapeBox, visioTextRoom } from './shape-box';

/** What was drawn for a shape, as far as measuring it goes. */
export interface MeasuredShape {
	/** A group its layers hide is not shown; it only places members that are. */
	shown: boolean;
	/** Where a projected outline can reach. */
	bounds?: SolidRender['bounds'] | undefined;
	/** How far the arrowheads reach beyond the outline. */
	reach?: number;
	boxes?: DrawnBoxes;
}

/** Boxes on the page, in inches with y up. */
export interface DrawnBoxes {
	/**
	 * The outlines with half the line's width and the arrowheads, painted or not: Visio mirrors a
	 * reflection about its bottom edge. Text, shadows and glows do not count.
	 */
	outline?: VisioBox | undefined;
	/** All that is painted, effects included. Only the room for filters and masks depends on it. */
	painted?: VisioBox | undefined;
}

/** The boxes of a shape that was drawn, with its members. Each shape is measured once. */
export function drawnBoxes(
	shape: VisioShape,
	world: VisioMatrix,
	all: ReadonlyMap<VisioShape, MeasuredShape>,
): DrawnBoxes {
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
		if (shadow && !shadow.inner)
			painted = joinVisioBoxes(
				painted,
				moveVisioBox(
					padVisioBox(moveVisioBox(painted, onPage(shadow, outline ?? painted)), shadow.blur),
					[1, 0, 0, 1, shadow.offsetX, shadow.offsetY],
				),
			);
		if (reflection && outline) {
			// As far below the outline as it reaches above.
			const low = 2 * outline[1] - outline[3] - reflection.distance - reflection.blur * 3;
			painted = joinVisioBoxes(painted, [painted[0], low, painted[2], low]);
		}
	}
	return (drawn.boxes = { outline, painted });
}

/**
 * Both ends of every open part of a path: the edges across them, and the half squares that extended
 * caps add before those edges.
 */
export function bluntLineEnds(
	d: string,
	width: number,
	beyond: number,
): { edges: string; squares: string } {
	const edges: string[] = [],
		squares: string[] = [];
	for (const [part] of d.matchAll(/M[^M]*/g))
		for (const side of ['start', 'end'] as const) {
			const place = visioArrowPlacement(part, side, beyond);
			if (!place) continue;
			const [x, y, , , right, top] = place;
			const across = [(-y * width) / 2, (x * width) / 2] as const;
			edges.push(
				`M ${right - across[0]} ${top - across[1]} L ${right + across[0]} ${top + across[1]}`,
			);
			if (beyond) squares.push(`M ${right - x * beyond} ${top - y * beyond} L ${right} ${top}`);
		}
	return { edges: edges.join(' '), squares: squares.join(' ') };
}

/** The gradient of a shadow, in one colour and as strong as that of the shape; none if that is even. */
export const shadowGradient = (
	gradient: VisioFillGradient | undefined,
	color: string,
): VisioFillGradient | undefined =>
	gradient?.stops.some((stop) => stop.opacity < 1)
		? { ...gradient, stops: gradient.stops.map((stop) => ({ ...stop, color })) }
		: undefined;

/**
 * The hatch of a shadow: that of the shape in one colour (`#rrggbb`), and the colour with the opacity
 * it has on average, for a PDF that has to blur it. None if it covers the shape evenly.
 */
export function shadowHatch(
	style: VisioStyle,
	color: string,
): { tile: VisioFillPattern; even: string } | undefined {
	const { fillForegroundOpacity: front = 1, fillBackgroundOpacity: back = 1 } = style;
	if (!style.fillPattern || front === back || !/^#[\da-f]{6}$/i.test(color)) return undefined;
	const pixels = fillPatternPixels(style.fillPatternIndex ?? 1, color, color, front, back);
	if (!pixels) return undefined;
	let cover = 0;
	for (let alpha = 3; alpha < pixels.length; alpha += 4) cover += pixels[alpha]! / 64;
	const even = color + Math.round(cover).toString(16).padStart(2, '0');
	return { tile: fillPatternTile(pixels), even };
}

/** Where a shadow falls in the shape's own inches: offsets are page inches (Y up). */
export function placedShadow(world: VisioMatrix, shadow: VisioShadow) {
	const [a, b, c, d] = world;
	const det = a * d - b * c;
	if (!Number.isFinite(det) || Math.abs(det) < 1e-12) return undefined;
	return {
		x: (d * shadow.offsetX - c * shadow.offsetY) / det,
		y: (-b * shadow.offsetX + a * shadow.offsetY) / det,
		blur: shadow.blur / Math.sqrt(Math.abs(det)),
	};
}

/**
 * How a scaled or slanted shadow changes what it copies, before it is moved, in the shape's own
 * inches; `box` holds that on the page. Visio 16 scales about the middle of the box, and slants
 * upwards from its bottom edge: what stood upright then leans by the angle and keeps its length.
 */
export function shapedShadow(
	world: VisioMatrix,
	shadow: VisioShadow,
	box: VisioBox,
): VisioMatrix | undefined {
	const inverse = invertVisioTransform(world);
	if (!inverse || (shadow.scale === undefined && shadow.oblique === undefined)) return undefined;
	return composeVisioTransform(inverse, composeVisioTransform(onPage(shadow, box), world));
}
function onPage({ scale = 1, oblique }: VisioShadow, box: VisioBox): VisioMatrix {
	const [left, bottom, right, top] = box;
	if (oblique === undefined) {
		const rest = (1 - scale) / 2;
		return [scale, 0, 0, scale, (left + right) * rest, (bottom + top) * rest];
	}
	const across = scale * Math.sin(oblique),
		up = scale * Math.cos(oblique);
	return [1, 0, across, up, -bottom * across, bottom * (1 - up)];
}

/** Where copies of a picture lie around it, in shares of the width added on every side. */
export const COPY_RING = /* @__PURE__ */ [12, 5].flatMap((count, inner) =>
	Array.from({ length: count }, (_, index) => {
		const angle = (index * 2 * Math.PI) / count;
		return [Math.cos(angle) / (inner + 1), Math.sin(angle) / (inner + 1)] as const;
	}),
);
/**
 * Whether a group casts the shadow of all it draws. Visio also does so for a group that casts the
 * shadow of its own geometry (`shadowScope`), once it has a glow or a reflection; one without
 * geometry then still casts none.
 */
export const castsWhole = ({ kind, geometry, style }: VisioShape): boolean =>
	!!style.shadow &&
	(!!style.shadow.group ||
		(kind === 'group' && geometry.length > 0 && !!(style.glow || style.reflection)));
