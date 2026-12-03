import type { Point } from '../geometry/element-transform';
import { EMU_PER_PIXEL } from '../units/constants';
import type { PicturePlacement } from './inline-model';
import type { GroupShapeChild } from './shape-model';

interface Bounds {
	minX: number;
	minY: number;
	maxX: number;
	maxY: number;
}

// Measured from Word's placement of VML polygon tips. The PDF can paint a thinner stroke
// with round joins after the drawing has already been aligned using these one-pixel miters.
const HALF_PEN = 0.5;
const MITER_DENOMINATOR = 2 / (16 * 16);

const samePoint = (a: Point | undefined, b: Point | undefined): boolean =>
	a !== undefined && b !== undefined && a.x === b.x && a.y === b.y;

function include(bounds: Bounds, x: number, y: number, dx = 0, dy = 0): void {
	bounds.minX = Math.min(bounds.minX, x - dx);
	bounds.minY = Math.min(bounds.minY, y - dy);
	bounds.maxX = Math.max(bounds.maxX, x + dx);
	bounds.maxY = Math.max(bounds.maxY, y + dy);
}

function strokePolygon(points: Point[], bounds: Bounds): void {
	const normals = points.map((a, i) => {
		const b = points[(i + 1) % points.length]!;
		const x = b.y - a.y;
		const y = a.x - b.x;
		const length = Math.hypot(x, y);
		return length > 0 ? { x: x / length, y: y / length } : undefined;
	});
	for (const [i, point] of points.entries()) {
		const next = normals[i];
		if (!next) continue;
		const end = points[(i + 1) % points.length]!;
		const dx = Math.abs(next.x) * HALF_PEN;
		const dy = Math.abs(next.y) * HALF_PEN;
		include(bounds, point.x, point.y, dx, dy);
		include(bounds, end.x, end.y, dx, dy);
		const prev = normals[(i + points.length - 1) % points.length];
		if (!prev) continue;
		const denominator = 1 + prev.x * next.x + prev.y * next.y;
		if (denominator < MITER_DENOMINATOR) continue;
		const turn = Math.sign(prev.x * next.y - prev.y * next.x);
		const scale = (turn * HALF_PEN) / denominator;
		include(bounds, point.x + (prev.x + next.x) * scale, point.y + (prev.y + next.y) * scale);
	}
}

/** Bounds used for aligned VML groups that contain closed, hairline freeforms. */
export function vmlAlignmentBounds(
	children: readonly GroupShapeChild[],
	widthPx: number,
	heightPx: number,
): PicturePlacement['effectExtentPx'] {
	const bounds: Bounds = { minX: Infinity, minY: Infinity, maxX: -Infinity, maxY: -Infinity };
	for (const child of children) {
		if (!child.shape) continue;
		const { vmlPaths, line } = child.shape;
		if (!vmlPaths || !line?.fill || line.fill.kind === 'none') continue;
		if ((line.widthEmu ?? Infinity) > EMU_PER_PIXEL) continue;
		for (const path of vmlPaths) {
			if (!path.width || !path.height) continue;
			const scaleX = child.widthPx / path.width;
			const scaleY = child.heightPx / path.height;
			let points: Point[] = [];
			for (const command of path.commands) {
				if (command.op === 'Z') {
					if (samePoint(points[0], points.at(-1))) points.pop();
					if (points.length >= 2) strokePolygon(points, bounds);
					points = [];
					continue;
				}
				if (command.op === 'M') points = [];
				if (command.op !== 'M' && command.op !== 'L') continue;
				const point = { x: child.xPx + command.x * scaleX, y: child.yPx + command.y * scaleY };
				if (!samePoint(points.at(-1), point)) points.push(point);
			}
		}
	}
	if (!Number.isFinite(bounds.minX + bounds.minY + bounds.maxX + bounds.maxY)) return undefined;
	return {
		left: Math.max(0, -Math.floor(bounds.minX - HALF_PEN + 1e-8)),
		top: Math.max(0, -Math.floor(bounds.minY - HALF_PEN + 1e-8)),
		right: Math.max(0, Math.ceil(bounds.maxX - 1e-8) - widthPx),
		bottom: Math.max(0, Math.ceil(bounds.maxY - 1e-8) - heightPx),
	};
}
