import { flattenSvgPath } from '../geometry/svg-path-flatten';
import type { VisioFillGradient, VisioGeometry } from './model';

/** The part of a shape a gradient spans, in local y-up inches. */
export interface VisioGradientArea {
	x: number;
	y: number;
	width: number;
	height: number;
}
/** Local coordinates to the frame the gradient is upright in, apart from its origin. */
type Turn = (x: number, y: number) => readonly [number, number];

/** Curves are sampled; 64 pieces keep the bounds of a circle within 0.02 percent. */
const CURVE_PIECES = 64;
/** Saved geometry repeats the shape's size with rounding; the size itself is then the better number. */
const ROUNDING = 1e-6;

/**
 * Visio 16 spans a gradient over the bounds of what it paints: all geometry sections with a fill, or
 * with a line for a line gradient. The shape's width and height do not matter, and may even be 0.
 * They are used here only for a shape without such geometry.
 */
export function visioGradientArea(
	geometry: readonly VisioGeometry[],
	paint: 'fill' | 'stroke',
	width: number,
	height: number,
	turn?: Turn,
): VisioGradientArea {
	let [minX, minY, maxX, maxY] = [Infinity, Infinity, -Infinity, -Infinity];
	const add = (x: number, y: number) => {
		const [px, py] = turn ? turn(x, y) : [x, y];
		minX = Math.min(minX, px);
		minY = Math.min(minY, py);
		maxX = Math.max(maxX, px);
		maxY = Math.max(maxY, py);
	};
	for (const part of geometry)
		if (part[paint])
			for (const loop of flattenSvgPath(part.path, CURVE_PIECES))
				for (const point of loop) add(point.x, point.y);
	if (!(maxX >= minX && maxY >= minY))
		for (const x of [0, width]) for (const y of [0, height]) add(x, y);
	const box = [minX, minY, maxX - width, maxY - height];
	if (!turn && box.every((value) => Math.abs(value) <= ROUNDING))
		return { x: 0, y: 0, width, height };
	return { x: minX, y: minY, width: maxX - minX, height: maxY - minY };
}

/** Puts a gradient made for an area of this size at the origin where the area is. */
export function placeGradient<T extends VisioFillGradient>(
	gradient: T,
	area: VisioGradientArea,
): T {
	const move = ([x, y]: readonly [number, number]) => [x + area.x, y + area.y] as const;
	if (gradient.type === 'linear' && gradient.boundingBoxAngle === undefined)
		return { ...gradient, start: move(gradient.start), end: move(gradient.end) };
	if (gradient.type === 'radial' && gradient.coordinateSpace === 'local')
		return { ...gradient, center: move(gradient.center) };
	return gradient;
}
