// Connectors (`draw:connector`, ODF 1.3 Part 3, 10.3.10): a straight one is its two end points, an
// elbow one also its path (`svg:d`), whose bends are the adjustments of `bentConnector2` to `5`.
// How a connector without a path runs "is implementation-dependent", so such an elbow is not read,
// nor are curved ones.
import { elbowWaypoints, type ElbowSegments } from '../../geometry/connector-elbow-geometry';
import type { ShapeNode } from '../model-shapes';
import { NS, attr } from './odf';
import { turnPoint, type OdsBox } from './transform';

const MAX_PATH = 2_000;
const MAX_POINTS = 64;
type Point = readonly [x: number, y: number];

/** The bends an elbow connector preset has, or undefined for any other shape. */
export const elbowSegments = (geometry: string): number | undefined => {
	const count = /^bentConnector([2-5])$/.exec(geometry)?.[1];
	return count ? Number(count) : undefined;
};

/** The corners of a path of horizontal and vertical lines, or undefined for any other path. */
function corners(path: string): Point[] | undefined {
	if (path.length > MAX_PATH || /[^MmLlHhVv\d\s,.eE+-]/.test(path)) return undefined;
	const found: Point[] = [];
	let command = '';
	let [x, y] = [0, 0];
	let pending: number | undefined;
	for (const [token] of path.matchAll(/[MmLlHhVv]|[-+]?(?:\d+\.?|\.)\d*(?:[eE][-+]?\d+)?/g)) {
		if (/^[a-z]$/i.test(token)) {
			if (pending !== undefined) return undefined;
			command = token;
			continue;
		}
		const value = Number(token);
		const relative = command === command.toLowerCase();
		const kind = command.toLowerCase();
		if (!kind || !Number.isFinite(value) || found.length > MAX_POINTS) return undefined;
		if (kind === 'h') x = relative ? x + value : value;
		else if (kind === 'v') y = relative ? y + value : value;
		else if (pending === undefined) {
			pending = value;
			continue;
		} else {
			[x, y] = relative ? [x + pending, y + value] : [pending, value];
			pending = undefined;
			// More points after a move are lines, and a second move starts another path.
			if (kind === 'm') {
				if (found.length) return undefined;
				command = relative ? 'l' : 'L';
			}
		}
		found.push([x, y]);
	}
	return found;
}

/** The corners without those in the middle of a line; undefined when a line is slanted. */
function bends(path: string): { points: Point[]; across: boolean } | undefined {
	const all = corners(path);
	const [start] = all ?? [];
	if (!all || !start) return undefined;
	const size = Math.max(...all.map(([x, y]) => Math.abs(x - start[0]) + Math.abs(y - start[1])));
	const none = size * 1e-3;
	const points: Point[] = [start];
	let first: boolean | undefined;
	let axis: boolean | undefined;
	for (const point of all) {
		const last = points.at(-1)!;
		const [dx, dy] = [Math.abs(point[0] - last[0]), Math.abs(point[1] - last[1])];
		if (dx <= none && dy <= none) continue;
		if (dx > none && dy > none) return undefined;
		const across = dx > none;
		first ??= across;
		if (axis === across) points.pop();
		points.push(point);
		axis = across;
	}
	return { points, across: first ?? true };
}

/** What an elbow connector between `start` and `end` is as a shape turned about its box. */
export function readElbow(
	el: Element,
	start: { x: number; y: number },
	end: { x: number; y: number },
): { shape: Partial<ShapeNode> & { geometry: string }; box: OdsBox } | undefined {
	const read = bends(attr(el, NS.svg, 'd') ?? '');
	const count = (read?.points.length ?? 0) - 1;
	if (!read || count < 1 || count > 5) return undefined;
	const [w, h] = [Math.abs(end.x - start.x), Math.abs(end.y - start.y)];
	const box = { x: Math.min(start.x, end.x), y: Math.min(start.y, end.y), w, h };
	const back = { x: end.x < start.x, y: end.y < start.y };
	if (count === 1)
		return {
			shape: {
				geometry: 'straightConnector1',
				...(back.x && { flipH: true }),
				...(back.y && { flipV: true }),
			},
			box,
		};
	// The presets start along their width; one that starts along its height is turned.
	const { points, across } = read;
	const [from, to] = [points[0]!, points[count]!];
	const adjustments: Record<string, number> = {};
	for (let index = 1; index <= count - 2; index++) {
		const axis = (index % 2 === 1) === across ? 0 : 1;
		const part = (points[index]![axis] - from[axis]) / (to[axis] - from[axis]);
		if (!Number.isFinite(part) || Math.abs(part) > 1_000) return undefined;
		adjustments[`adj${index}`] = Math.round(part * 100_000);
	}
	const [flipH, flipV] = across ? [back.x, back.y] : [back.y, !back.x];
	const shape = {
		geometry: `bentConnector${count}`,
		...(count > 2 && { adjustments }),
		...(!across && { rotation: 90 }),
		...(flipH && { flipH }),
		...(flipV && { flipV }),
	};
	const centre = { x: box.x + w / 2, y: box.y + h / 2 };
	return {
		shape,
		box: across ? box : { x: centre.x - h / 2, y: centre.y - w / 2, w: h, h: w },
	};
}

/** The corners of an elbow connector in its box, from its start to its end, as it is drawn. */
export function elbowPath(shape: ShapeNode, box: OdsBox): { x: number; y: number }[] {
	const { w, h } = box;
	const count = elbowSegments(shape.geometry) ?? 3;
	const adjust = (index: number) => (shape.adjustments?.[`adj${index}`] ?? 50_000) / 100_000;
	const points: Point[] =
		count === 2
			? [
					[0, 0],
					[w, 0],
					[w, h],
				]
			: elbowWaypoints(
					0,
					0,
					w,
					h,
					w,
					h,
					count as ElbowSegments,
					adjust(1),
					adjust(2),
					adjust(3),
				).map(([x, y]) => [x, y]);
	return points.map(([x, y]) =>
		turnPoint(box, shape.rotation ?? 0, {
			x: box.x + (shape.flipH ? w - x : x),
			y: box.y + (shape.flipV ? h - y : y),
		}),
	);
}
