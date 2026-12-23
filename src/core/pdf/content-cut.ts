/**
 * What clipping paths leave of painted shapes (ISO 32000-1 section 8.5.4). Curves become lines
 * within `CURVE_TOLERANCE`, and what a fill or a stroke shares with the clip is worked out as
 * polygons (`geometry/polygon-region.ts`). A straight rule stays one where it can, as tables and
 * underlines are read from rules. Loaded by the first page on which a clip cuts something.
 */
import {
	intersectRegions,
	regionArea,
	type Region,
	type RegionBudget,
	type RegionPoint,
} from '../geometry/polygon-region';
import { strokeOutline } from '../geometry/stroke-outline';
import { pointBounds, type ClipBox } from './content-clip';
import {
	filledPath,
	MAX_SEGMENTS,
	rectangle,
	type CutRequest,
	type Outline,
	type PaintStyle,
} from './content-paths';
import { apply, type Matrix } from './matrix';
import type { PdfPagePath, PdfPageRule, PdfPathSegment } from './page-content';
import { CURVE_TOLERANCE, pathLines } from './path-lines';

const READING: Matrix = [1, 0, 0, 1, 0, 0];
/**
 * The part of an area that rounding and flattening may lose before a shape counts as cut, and the
 * most that is in square points: in a shape as large as the page a small hole is less than the part.
 */
const SAME = 0.002;
const SAME_AREA = 1;
/** The thinnest line drawn (points): zero width is one device pixel. */
const HAIRLINE = 0.25;
/** The widest line (points) still kept as a rule when the clip cuts its ends at a slant. */
const THIN = 3;

export interface CutResult {
	rules: PdfPageRule[];
	paths: PdfPagePath[];
	/** Shapes that could not be cut, by reason. */
	leftOut: ('clip' | 'size')[];
}

interface ClipRegion extends Region {
	area: number;
}

const regions = new WeakMap<ClipBox, ClipRegion | undefined>();

const box = ({ x0, y0, x1, y1 }: Pick<ClipBox, 'x0' | 'y0' | 'x1' | 'y1'>): RegionPoint[] => [
	[x0, y0],
	[x1, y0],
	[x1, y1],
	[x0, y1],
];

/** The path as a region in the space `m` leads to; undefined when it is too long to work with. */
export function pathRegion(
	segments: readonly PdfPathSegment[],
	m: Matrix,
	evenOdd: boolean | undefined,
	budget: RegionBudget,
): Region | undefined {
	if (budget.left < 0 || segments.length > MAX_SEGMENTS) return undefined;
	const polygons = pathLines(segments, m, CURVE_TOLERANCE)
		.map((line) => line.points)
		.filter((points) => points.length > 2);
	budget.left -= polygons.reduce((sum, points) => sum + points.length, 0);
	return { polygons, evenOdd };
}

/** The region of `clip`, worked out once; undefined when it is not known or costs too much. */
export function clipRegion(clip: ClipBox, budget: RegionBudget): ClipRegion | undefined {
	// The clips each other one was cut from, outermost last, so a long chain needs no recursion.
	const chain: ClipBox[] = [];
	for (let at: ClipBox | undefined = clip; at && !regions.has(at); at = at.both?.[0])
		chain.push(at);
	const own = (part: ClipBox): Region | undefined =>
		part.rect
			? { polygons: [box(part)] }
			: part.outline && pathRegion(part.outline, READING, part.evenOdd, budget);
	for (const part of chain.reverse()) {
		const [first, second] = part.both ?? [];
		const a = first ? regions.get(first) : own(part);
		const b = second && (second.both ? clipRegion(second, budget) : own(second));
		const region = a && (!second || b) ? intersectRegions(a, b, budget) : undefined;
		regions.set(part, region && { ...region, area: regionArea(region) });
	}
	return regions.get(clip);
}

const outlineOf = ({ polygons }: Region): Outline => ({
	segments: polygons.flatMap((points): PdfPathSegment[] => [
		...points.map(([x, y], index): PdfPathSegment => ({ op: index ? 'L' : 'M', x, y })),
		{ op: 'Z' },
	]),
	...pointBounds(polygons.flat()),
});

/** Whether `area` is all of `whole`, areas in units of which `scale` make a square point. */
export const isWhole = (area: number, whole: number, scale = 1): boolean =>
	whole - area <= Math.min(whole * SAME, SAME_AREA * scale);

type Cut = 'none' | 'all' | 'clip' | 'size' | (Outline & { evenOdd?: boolean | undefined });

/** What `clip` leaves of `region`: nothing (`none`), `all` of it, an outline, or why it is unknown. */
function cutRegion(region: Region | undefined, clip: ClipBox, budget: RegionBudget): Cut {
	const cutter = clipRegion(clip, budget);
	const whole = cutter && region && intersectRegions(region, undefined, budget);
	const left = whole && intersectRegions(whole, cutter, budget);
	if (!left) return 'clip';
	const area = regionArea(left);
	if (!left.polygons.length || area === 0) return 'none';
	if (isWhole(area, regionArea(whole))) return 'all';
	// A shape over the whole clip shows the clip itself, whose curves are still known.
	if (clip.outline && isWhole(area, cutter.area)) {
		const { outline: segments, x0, y0, x1, y1, evenOdd } = clip;
		return { segments, x0, y0, x1, y1, evenOdd };
	}
	const outline = outlineOf(left);
	return outline.segments.length > MAX_SEGMENTS ? 'size' : outline;
}

/** The region a stroke covers, in reading coordinates. */
function strokeRegion(
	segments: readonly PdfPathSegment[],
	m: Matrix,
	style: PaintStyle,
	budget: RegionBudget,
): Region | undefined {
	const scale = Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2])) || Math.hypot(m[0], m[1]) || 1;
	if (budget.left < 0) return undefined;
	// The pen is round in user space, so it is drawn there and mapped with the path.
	const tolerance = CURVE_TOLERANCE / scale;
	const polygons = strokeOutline(
		pathLines(segments, READING, tolerance),
		{
			width: Math.max(style.lineWidth, HAIRLINE / scale),
			cap: style.lineCap ?? 0,
			join: style.lineJoin ?? 0,
			miterLimit: style.miterLimit ?? 10,
			dash: style.dash,
			dashPhase: style.dashPhase ?? 0,
		},
		tolerance,
	)?.map((points) => points.map(([x, y]) => apply(m, x, y)));
	if (!polygons) return undefined;
	budget.left -= polygons.reduce((sum, points) => sum + points.length, 0);
	return { polygons };
}

const line = (rule: PdfPageRule, x0: number, y0: number, x1: number, y1: number) => ({
	...rule,
	x0,
	y0,
	x1,
	y1,
});

/** What the clip leaves of a horizontal or vertical line, as shorter lines where that is what it is. */
function cutLine(rule: PdfPageRule, clip: ClipBox, budget: RegionBudget): Cut | PdfPageRule[] {
	const half = Math.max(rule.lineWidth, HAIRLINE) / 2;
	const flat = rule.x1 - rule.x0 >= rule.y1 - rule.y0;
	const [x, y] = [(rule.x0 + rule.x1) / 2, (rule.y0 + rule.y1) / 2];
	const band = flat
		? { x0: rule.x0, y0: y - half, x1: rule.x1, y1: y + half }
		: { x0: x - half, y0: rule.y0, x1: x + half, y1: rule.y1 };
	const cut = cutRegion({ polygons: [box(band)] }, clip, budget);
	if (typeof cut === 'string') return cut;
	const cutter = clipRegion(clip, budget);
	const left = cutter && intersectRegions({ polygons: [box(band)] }, cutter, budget);
	if (!left) return 'clip';
	const pieces: PdfPageRule[] = [];
	for (const points of left.polygons) {
		const part = pointBounds(points);
		const length = flat ? part.x1 - part.x0 : part.y1 - part.y0;
		// A slanted end is no more than the line's own width off; a line cut along its length is not one.
		const covered = regionArea({ polygons: [points] }) / (length * 2 * half);
		if (covered < (rule.lineWidth <= THIN && length > 4 * half ? 0.5 : 0.9)) return cut;
		pieces.push(flat ? line(rule, part.x0, y, part.x1, y) : line(rule, x, part.y0, x, part.y1));
	}
	return pieces;
}

/** `value` without the entries `keys` name. */
function without<T extends object, K extends keyof T>(value: T, ...keys: K[]): Omit<T, K> {
	const copy = { ...value };
	for (const key of keys) delete copy[key];
	return copy;
}

/** Cuts a painted shape by its clip. */
export function cutPainted(request: CutRequest, budget: RegionBudget): CutResult {
	const { clip, segments, matrix, style, whole, evenOdd } = request;
	const out: CutResult = { rules: [], paths: [], leftOut: [] };
	/** Adds a cut fill, or what is painted without the clip when all of it shows. */
	const fill = (cut: Cut, paint: PaintStyle, uncut: () => void) => {
		if (cut === 'all') uncut();
		else if (cut === 'clip' || cut === 'size') out.leftOut.push(cut);
		else if (cut !== 'none')
			out.paths.push({ ...filledPath(paint, cut, cut.evenOdd), lineWidth: 0 });
	};
	/** A stroke is filled with its own colour once it is an outline. */
	const pen: PaintStyle = {
		...style,
		fill: style.stroke,
		fillAlpha: style.strokeAlpha,
		fillGradient: undefined,
		fillPatternFill: undefined,
	};
	if ('path' in whole) {
		const { path } = whole;
		const filled = request.filled
			? cutRegion(pathRegion(segments, matrix, evenOdd, budget), clip, budget)
			: 'none';
		const stroked = request.stroked
			? cutRegion(strokeRegion(segments, matrix, style, budget), clip, budget)
			: 'none';
		if (request.filled && request.stroked && filled === 'all' && stroked === 'all')
			return { ...out, paths: [path] };
		fill(filled, style, () => out.paths.push(without(path, 'stroke', 'strokeAlpha', 'dash')));
		fill(stroked, pen, () =>
			out.paths.push(without(path, 'fill', 'fillAlpha', 'gradient', 'patternFill', 'evenOdd')),
		);
		return out;
	}
	for (const rule of whole.rules) {
		if (rule.kind === 'line') {
			// A line that is only filled paints nothing.
			if (!rule.stroked) continue;
			const cut = cutLine(rule, clip, budget);
			if (Array.isArray(cut)) out.rules.push(...cut);
			else fill(cut, pen, () => out.rules.push(rule));
			continue;
		}
		const corners = box(rule);
		const outline = outlineOf({ polygons: [corners] }).segments;
		// The rule is in reading coordinates already, and so are its width and its dashes.
		const scale = Math.hypot(matrix[0], matrix[1]) || 1;
		const drawn = {
			...style,
			lineWidth: rule.lineWidth,
			dash: rule.dash ?? [],
			dashPhase: (style.dashPhase ?? 0) * scale,
		};
		const filled = rule.filled ? cutRegion({ polygons: [corners] }, clip, budget) : 'none';
		const stroked = rule.stroked
			? cutRegion(strokeRegion(outline, READING, drawn, budget), clip, budget)
			: 'none';
		if (rule.filled && rule.stroked && filled === 'all' && stroked === 'all') {
			out.rules.push(rule);
			continue;
		}
		const inner = { ...without(rule, 'strokeColor', 'dash'), stroked: false };
		if (typeof filled !== 'string' && isBox(filled)) {
			// A rectangle cut to a rectangle is still a rule, such as a table cell's shading.
			const { x0, y0, x1, y1 } = filled;
			out.rules.push({ ...inner, x0, y0, x1, y1 });
		} else fill(filled, style, () => out.rules.push(inner));
		fill(stroked, pen, () =>
			out.rules.push({
				...without(rule, 'gradient', 'patternFill', 'alpha', 'strokeColor'),
				filled: false,
				color: style.stroke,
				...(style.strokeAlpha < 1 && { alpha: style.strokeAlpha }),
			}),
		);
	}
	return out;
}

/** Whether an outline is one axis-aligned rectangle. */
const isBox = ({ segments }: Outline): boolean =>
	segments.length === 5 &&
	rectangle(segments.flatMap((part) => (part.op === 'Z' ? [] : [[part.x, part.y] as const])));

/** The region a shading fills (`sh`): the clip itself. Undefined when it is not known. */
export function clipPath(
	clip: ClipBox,
	style: PaintStyle,
	budget: RegionBudget,
): PdfPagePath | undefined {
	const region = clip.outline ? undefined : clipRegion(clip, budget);
	const outline = clip.outline
		? { ...clip, segments: clip.outline }
		: region && { ...outlineOf(region), evenOdd: false };
	if (!outline || outline.segments.length > MAX_SEGMENTS) return undefined;
	return { ...filledPath(style, outline, outline.evenOdd), lineWidth: 0 };
}
