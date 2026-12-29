/** What the solid of a shape is made of: its filled area with the line around it, or the line alone. */
import { encodeBase64 } from '../../digest/base64';
import type { WallBudget } from '../extrusion-walls';
import { visioDrawsArrowheads, layoutVisioArrowPath, visioArrowPlacement } from '../arrow-path';
import { visioFilledArrow } from '../filled-arrow';
import { closedOutline, visioFillOutline } from '../fill-outline';
import type { VisioGeometry, VisioShape } from '../model';
import { visioOpenArrowPath } from '../open-arrow';
import { flattenPath, polygonData, type FlatSubpath, type Point2 } from '../solid-3d';
import type { ReliefArea } from './relief-field';
import { grownOutlines, reliefEdges } from './relief-outline';
import type { ReliefLine, ReliefRequest } from './relief-paint';
import { strokeArea } from './relief-stroke';
import { visioStrands } from '../ui/compound-line';
import { gradientAt, hatchAt, meanColor } from './solid-paint';

/** Steps a curve of an outline is cut into. */
export const CURVE = 16;

export interface Body {
	area: ReliefArea;
	/** The line around a filled area, which is one solid with it. */
	line?: ReliefLine;
	/** The color where it has only one, else what stands for them. */
	fill: string;
	opacity: number;
	plain: boolean;
	fillAt?: ReliefRequest['fillAt'];
	/** Tells the paint of one solid from that of another. */
	paintKey?: string;
	/** The surface of the picture itself, over its frame. */
	picture?: NonNullable<ReliefRequest['picture']>;
	/** Whether the area is one or more lines. */
	stroke?: true;
}

export const flat = (d: string): FlatSubpath[] => flattenPath(d, CURVE) ?? [];

export function outlinesOf(paths: readonly FlatSubpath[]): Point2[][] {
	return paths.flatMap(({ points: all, closed }) => {
		const points = [...all];
		const [first, last] = [points[0]!, points[points.length - 1]!];
		if (points.length > 1 && Math.hypot(first.x - last.x, first.y - last.y) < 1e-9) points.pop();
		return closed && points.length > 2 ? [points] : [];
	});
}
export interface Shrink {
	cx: number;
	cy: number;
	kx: number;
	ky: number;
}
/**
 * Visio paints the line and fill of a solid a little smaller than the solid itself, which shows on a
 * thick line: its inner edge lies further inside. The point it shrinks to and the factors, for the
 * outer edge of a solid with a line `width` wide.
 */
export function shrunk(outer: readonly Point2[], width: number): Shrink {
	const [xs, ys] = [outer.map((p) => p.x), outer.map((p) => p.y)];
	const [left, bottom] = [xs.reduce((a, b) => Math.min(a, b)), ys.reduce((a, b) => Math.min(a, b))];
	const [right, top] = [xs.reduce((a, b) => Math.max(a, b)), ys.reduce((a, b) => Math.max(a, b))];
	const factor = (size: number) => size / (size + width);
	return {
		cx: (left + right) / 2,
		cy: (bottom + top) / 2,
		kx: factor(right - left),
		ky: factor(top - bottom),
	};
}

/** The solid of a shape without line ends (`withoutLineEnds`); `turned` when its hatch turns with it. */
export function bodyOf(shape: VisioShape, walls: WallBudget, turned = false): Body | undefined {
	const { style, geometry } = shape;
	const lined =
		style.linePattern !== 0 &&
		style.lineWidth > 0 &&
		!geometry.some((section) => section.pattern?.line);
	const strokes = geometry.filter((section) => section.stroke);
	const filled = geometry.filter((section) => section.fill);
	const pattern = filled.some((section) => section.pattern?.fill?.length);
	if (!filled.length || (style.fill === 'none' && !pattern)) {
		if (!lined || !strokes.length) return undefined;
		// Whatever its dashes and strands, a line alone is one solid.
		const paths = strokes.flatMap((section) => flat(section.pattern?.path ?? section.path));
		const area = strokeArea(paths, style.lineWidth);
		const [fill, opacity] = [style.lineColor, style.lineOpacity];
		return area && { area, fill, opacity, plain: !style.lineGradient, stroke: true };
	}
	const outlines = filled.flatMap((section) =>
		outlinesOf(flat(closedOutline(visioFillOutline(section.path)))),
	);
	const edges = reliefEdges(outlines, walls);
	if (!edges.length) return undefined;
	const { fillGradient, lineGradient, fillOpacity, lineOpacity, lineWidth } = style;
	const box = { x: 0, y: 0, width: shape.width || 1, height: shape.height || 1 };
	const { fillPattern } = style;
	const hatch = turned && fillPattern && hatchAt(fillPattern);
	const fillAt = hatch || (fillGradient && gradientAt(fillGradient, box));
	const paint = pattern
		? filled.find((section) => section.pattern?.fill)?.pattern?.fill?.[0]
		: undefined;
	const around = lined && strokes.length >= filled.length;
	const body: Body = {
		area: { edges, fills: [edges], reach: Infinity },
		fill: paint ? meanColor(paint.style) : meanColor(style),
		opacity: fillOpacity,
		plain:
			!pattern &&
			(!fillPattern || !!hatch) &&
			!(around && lineGradient) &&
			(!fillGradient || (!!fillAt && fillGradient.stops.every((stop) => stop.opacity === 1))),
		fillAt,
		...(fillAt && {
			paintKey: hatch ? encodeBase64(fillPattern!.bytes) : JSON.stringify(fillGradient),
		}),
	};
	if (!around) return body;
	const own: ReliefLine = { color: style.lineColor, width: lineWidth, opacity: lineOpacity };
	const strands = visioStrands(style.lineCompound);
	const dashed = style.linePattern > 1;
	if (!dashed && !strands && fillOpacity === 1 && lineOpacity === 1) return { ...body, line: own };
	const round = style.lineCap !== 'butt' && style.lineCap !== 'square';
	const grown = grownOutlines(outlines, edges, lineWidth / 2, round);
	return {
		...body,
		// Where along an outline its dashes are is not known from the distance to the edge.
		plain: body.plain && !dashed,
		line: {
			...own,
			outer: reliefEdges(grown, walls),
			...(dashed && { dashed }),
			// The strands count from the left of the line, which is the inside of most outlines.
			...(strands && {
				strands: turnsLeft(outlines[0]!) ? strands.map(([a, b]) => [1 - b, 1 - a]) : strands,
			}),
		},
	};
}

const turnsLeft = (points: readonly Point2[]): boolean =>
	points.reduce((sum, p, i) => {
		const q = points[(i + 1) % points.length]!;
		return sum + p.x * q.y - q.x * p.y;
	}, 0) > 0;

/**
 * The shapes a line with line ends is as a solid: the line, cut back to where its ends begin, and over
 * it each end. Any other shape is one of itself.
 */
export function withoutLineEnds(shape: VisioShape): VisioShape[] {
	const { style, geometry } = shape;
	if ((!style.startArrow && !style.endArrow) || style.linePattern === 0) return [shape];
	if (geometry.some((section) => section.fill && style.fill !== 'none')) return [shape];
	const { lineWidth: width } = style;
	const codes = {
		start: [style.startArrow ?? 0, style.startArrowSize ?? 2, width],
		end: [style.endArrow ?? 0, style.endArrowSize ?? 2, width],
	} as const;
	const solid = { start: visioFilledArrow(...codes.start), end: visioFilledArrow(...codes.end) };
	const ends: VisioGeometry[] = [];
	const lines = geometry.map((section): VisioGeometry => {
		if (!section.stroke || !visioDrawsArrowheads(section)) return section;
		const layout = layoutVisioArrowPath(section.path, solid.start, solid.end, section.ends);
		const path = layout?.path ?? section.path;
		for (const side of ['start', 'end'] as const) {
			const glyph = solid[side]?.path ?? visioOpenArrowPath(...codes[side]);
			const setback = (solid[side] && layout?.[`${side}Setback`]) ?? 0;
			const place = glyph && visioArrowPlacement(path, side, setback);
			if (!place) continue;
			const [a, b, c, d, e, f] = place;
			const moved = flat(glyph).map(({ points, closed }) =>
				polygonData(
					points.map(({ x, y }) => ({ x: a * x + c * y + e, y: b * x + d * y + f })),
					closed,
				),
			);
			const filled = solid[side]?.filled === true;
			ends.push({ path: moved.join(' '), fill: filled, stroke: !filled });
		}
		return { ...section, path };
	});
	const { fillGradient: _, fillPattern: _pattern, lineGradient: _line, ...rest } = style;
	const bare = { startArrow: 0, endArrow: 0 };
	const { lineColor: fill, lineOpacity: fillOpacity } = style;
	return [
		{ ...shape, geometry: lines, style: { ...style, ...bare } },
		...ends.map((end) => ({
			...shape,
			geometry: [end],
			style: { ...rest, ...bare, ...(end.fill && { fill, fillOpacity, linePattern: 0 }) },
		})),
	];
}
