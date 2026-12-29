/**
 * The bevel of a shape as a picture.
 *
 * Visio 16 draws a beveled shape as a solid: its bevel is a surface between the outline and the
 * face, with mitred corners, lit by lamps that turn with the shape. Neither a gradient nor a filter
 * of SVG draws that, so the surface is worked out here point by point. On a shape that faces the
 * viewer the picture holds only what the light changes, over the fill and line that are drawn as
 * paths; of a turned one, and of a clear material, it holds the colors themselves.
 */
import { encodeBase64 } from '../../digest/base64';
import { encodePng } from '../../drawingml/raster-encode';
import { shrunk } from './solid-body';
import { bevelSurface, PROFILE_STEPS } from './bevel-profiles';
import { isClear, newLit, shapeLight } from './light-rigs';
import { paintTurned, turnedBox } from './relief-turned';
import {
	OUTSIDE,
	reliefBands,
	reliefField,
	type Band,
	type Box,
	type ReliefArea,
	type ReliefBudget,
} from './relief-field';
import {
	addPlace,
	addRim,
	behindRim,
	clamp,
	FINER,
	newCanvas,
	rgbOf,
	type Canvas,
	type Relief,
	type ReliefPaint,
	type ReliefRequest,
} from './relief-paint';

/** Pixels to an inch at the least and at the most. A coarse bevel is better than none. */
const DENSITY = [24, 240] as const;

export interface ReliefPicture extends Box {
	href: string;
	/** Whether the picture shows the shape itself and not only the light on it. */
	whole: boolean;
}

/** Where the bands of a bevel start and stop at most. */
function boxOf(bands: readonly Band[]): Box {
	let [left, bottom, right, top] = [Infinity, Infinity, -Infinity, -Infinity];
	for (const { start, stop } of bands)
		for (const { x, y } of [start(0), stop(0)]) {
			left = Math.min(left, x);
			right = Math.max(right, x);
			bottom = Math.min(bottom, y);
			top = Math.max(top, y);
		}
	return { x: left, y: bottom, width: right - left, height: top - bottom };
}
/** Places to a unit for the grids of a solid over some boxes: `share` of them all together at most. */
function placesPerUnit(boxes: readonly Box[], unit: number, share: number): number {
	const [low, high] = DENSITY.map((density) => density * unit * FINER) as [number, number];
	const area = boxes.reduce((sum, { width, height }) => sum + width * height, 0);
	// Whole rows and columns, and one around a turned box.
	const cost = (scale: number) =>
		boxes.reduce((sum, { width, height }) => sum + (width * scale + 2) * (height * scale + 2), 0);
	let scale = Math.min(high, Math.sqrt(share / area) || high);
	while (scale > low && cost(scale) > share) scale *= 0.97;
	return Math.max(low, scale);
}

function paintFlat(relief: Relief, canvas: Canvas, whole: boolean): void {
	const { field, slope, light, width } = relief;
	const { depth, intoX, intoY, scale, columns, rows } = field;
	const radius = (relief.request.contour?.width ?? 0) / 2;
	const lit = newLit();
	let [lastX, lastY] = [NaN, NaN];
	for (let row = 0; row < rows; row++) {
		const y = field.y + (row + 0.5) / scale;
		// Rows of a picture run downwards.
		const line = canvas.rows - 1 - Math.trunc(row / FINER);
		for (let column = 0; column < columns; column++) {
			const index = row * columns + column;
			const t = depth[index]!;
			if (t === OUTSIDE) continue;
			const x = field.x + (column + 0.5) / scale;
			const at = 4 * (line * canvas.columns + Math.trunc(column / FINER));
			if (t < radius && behindRim(radius, t, relief.rise(t), 0, 1)) {
				addRim(canvas.values, at, relief);
				continue;
			}
			// The face is drawn as it is already.
			if (t >= width && !whole && relief.request.faceLit) continue;
			const rise = t >= width ? 0 : slope(t);
			const [nx, ny] = [-rise * intoX[index]!, -rise * intoY[index]!];
			if (nx !== lastX || ny !== lastY) {
				const long = Math.sqrt(rise * rise + 1);
				light(nx / long, ny / long, 1 / long, 0, 0, 1, lit);
				lastX = nx;
				lastY = ny;
			}
			addPlace(canvas.values, at, relief, x, y, t, lit, whole);
		}
	}
}

function pictureOf({ columns, rows, values }: Canvas): string {
	const rgb = new Uint8Array(columns * rows * 3);
	const alpha = new Uint8Array(columns * rows);
	for (let i = 0; i < alpha.length; i++) {
		const cover = values[4 * i + 3]!;
		if (cover <= 0) continue;
		alpha[i] = Math.round((255 * cover) / FINER ** 2);
		for (let c = 0; c < 3; c++)
			rgb[3 * i + c] = Math.round(255 * clamp(values[4 * i + c]! / cover));
	}
	return `data:image/png;base64,${encodeBase64(encodePng(columns, rows, rgb, alpha))}`;
}

/** Characters of pictures to keep. */
const KEPT = 40_000_000;
let size = 0;
/** Pictures drawn before: a page is drawn anew with every edit, and its bevels are mostly the same. */
const kept = new Map<string, ReliefPicture>();

function keyOf(request: ReliefRequest, density: number): string {
	const { projection, area, fillAt: _, line, ...rest } = request;
	const outline = area.edges.map(({ from, to }) => [from.x, from.y, to.x, to.y]);
	const seen = projection && [
		projection.eye,
		projection.perspective,
		...[
			[0, 0, 0],
			[1, 0, 0],
			[0, 1, 0],
			[1, 1, 1],
		].map(([x, y, z]) => projection.point(x!, y!, z)),
	];
	const pen = line && { ...line, outer: line.outer?.length };
	return JSON.stringify([rest, pen, outline, area.reach, seen, Math.round(density)]);
}

/**
 * The bevel of a shape, or undefined when it has none or costs more than `budget` has left; that is
 * told by `budget.short`.
 */
export function reliefPicture(
	request: ReliefRequest,
	budget: ReliefBudget & { short?: boolean },
	split = false,
): ReliefPicture | undefined {
	const { area, bevel, unit, projection, line, plain } = request;
	const width = bevel.width / unit;
	const height = bevel.height / unit;
	if (!(width > 0 && height > 0)) return undefined;
	const before = (line?.width ?? 0) / 2;
	const radius = (request.contour?.width ?? 0) / 2;
	const reach = Math.max(width, 2 * before, radius);
	const bands = reliefBands(area.edges, before, Math.min(area.reach, reach));
	const box = boxOf(bands);
	if (!(box.width > 0 && box.height > 0)) return undefined;
	const grids = [
		box,
		...(line?.outer ? [box] : []),
		...(projection ? [turnedBox(box, height, projection)] : []),
	];
	// A turned shape is worked out twice: where its bevels are, and what is seen of them.
	// Two passes through a translucent panel share one bevel's allowance. Other shapes
	// keep their resolution when the panel changes transparency.
	const scale = placesPerUnit(grids, unit, projection && !split ? budget.each : budget.each / 2);
	const key = keyOf(request, scale);
	const known = kept.get(key);
	if (known) return known;
	const field = reliefField(area, bands, before, box, scale, budget);
	if (!field) {
		budget.short = true;
		return undefined;
	}
	const surface = bevelSurface(bevel.type);
	const [fill, stroke] = [rgbOf(request.fill), rgbOf(line?.color ?? request.fill)];
	const steep = height / width;
	const { cx, cy, kx, ky } = shrunk(
		[
			{ x: box.x, y: box.y },
			{ x: box.x + box.width, y: box.y + box.height },
		],
		2 * before,
	);
	const around: ReliefArea | undefined = line?.outer && {
		edges: line.outer,
		fills: [line.outer],
		reach: line.width,
	};
	const drawn =
		around && reliefField(around, reliefBands(line!.outer!, 0, line!.width), 0, box, scale, budget);
	if (around && !drawn) {
		budget.short = true;
		return undefined;
	}
	const across = drawn ?? field;
	const depthAt = (x: number, y: number): number => {
		const column = Math.floor((x - across.x) * scale);
		const row = Math.floor((y - across.y) * scale);
		if (column < 0 || row < 0 || column >= across.columns || row >= across.rows) return OUTSIDE;
		return across.depth[row * across.columns + column]!;
	};
	const light = shapeLight(bevel, request.lamps);
	const face = newLit();
	light(0, 0, 1, 0, 0, 1, face);
	/** The line and the fill: `solid-parts.ts` draws them there, but for a turned shape or a pattern. */
	const own: ReliefPaint = (x, y, _t, out) => {
		const [px, py] = before ? [cx + (x - cx) / kx, cy + (y - cy) / ky] : [x, y];
		const depth = before ? depthAt(px, py) / (2 * before) : 1;
		// Only a drawing on the solid ends inside it.
		const inside = !drawn || depth >= 0;
		const onLine =
			inside &&
			depth < 1 &&
			(!line!.strands || line!.strands.some(([a, b]) => depth >= a! && depth < b!));
		const over = onLine ? line!.opacity : 0;
		const paint = request.fillAt?.(px, py) ?? fill;
		const under = depth >= (drawn ? 0.5 : 1) ? request.opacity * (paint[3] ?? 1) * (1 - over) : 0;
		const all = over + under;
		for (let c = 0; c < 3; c++) out[c] = all ? (stroke[c]! * over + paint[c]! * under) / all : 0;
		out[3] = all;
	};
	const relief: Relief = {
		request,
		field,
		before,
		width,
		height,
		slope: (t) => steep * surface.slopes[Math.round((t / width) * PROFILE_STEPS)]!,
		rise: (t) => height * surface.heights[Math.round(Math.min(1, t / width) * PROFILE_STEPS)]!,
		rim: rgbOf(request.contour?.color ?? ''),
		paint: own,
		light,
		face,
	};
	let picture: { canvas: Canvas; box: Box } | undefined;
	const whole =
		plain &&
		(request.picture === 'alpha' ||
			!!projection ||
			!!drawn ||
			request.opacity < 1 ||
			isClear(bevel.material));
	if (projection) picture = paintTurned(relief, bands, surface, projection, budget, whole);
	else {
		const canvas = newCanvas(field.columns, field.rows);
		paintFlat(relief, canvas, whole);
		picture = {
			canvas,
			// Rows count from the top, so what a last half row of places leaves free lies above.
			box: {
				x: field.x,
				y: field.y,
				width: (canvas.columns * FINER) / scale,
				height: (canvas.rows * FINER) / scale,
			},
		};
	}
	if (!picture) {
		budget.short = true;
		return undefined;
	}
	const result: ReliefPicture = { ...picture.box, href: pictureOf(picture.canvas), whole };
	size += key.length + result.href.length;
	for (const [old, { href }] of kept) {
		if (size <= KEPT) break;
		kept.delete(old);
		size -= old.length + href.length;
	}
	kept.set(key, result);
	return result;
}
