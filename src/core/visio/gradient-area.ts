import type { VisioFillGradient, VisioGeometry, VisioMatrix } from './model';
import { IDENTITY_AFFINE } from '../geometry/affine';
import { joinVisioBoxes, moveVisioBox, visioPathBox, type VisioBox } from './ui/path-box';

/** The part of a shape a gradient spans, in inches with y up. */
export interface VisioGradientArea {
	x: number;
	y: number;
	width: number;
	height: number;
}
/** Which geometry sections count. Those hidden by `NoShow` are in no list of geometry. */
export type VisioGradientSections = 'fill' | 'stroke' | 'all';

/** Saved geometry repeats the shape's size with rounding; the size itself is then the better number. */
const ROUNDING = 1e-6;

/**
 * The bounds Visio 16 spans a gradient over (`gradient-area-native.md`, `gradient-sections-native.md`):
 * those of the outlines of some geometry sections, moved by `turn`. The shape's width and height do
 * not matter, and may even be 0. They are used only for a shape without such geometry.
 */
export function visioGradientArea(
	geometry: readonly VisioGeometry[],
	sections: VisioGradientSections,
	width: number,
	height: number,
	turn?: VisioMatrix,
): VisioGradientArea {
	let box: VisioBox | undefined;
	for (const part of geometry) {
		if (sections !== 'all' && !part[sections]) continue;
		const own = visioPathBox(part.path, turn ?? IDENTITY_AFFINE);
		if (own) box = joinVisioBoxes(box, own);
	}
	const size: VisioBox = [0, 0, width, height];
	if (!box) box = turn ? moveVisioBox(size, turn) : size;
	else if (!turn && box.every((value, side) => Math.abs(value - size[side]!) <= ROUNDING))
		box = size;
	return { x: box[0], y: box[1], width: box[2] - box[0], height: box[3] - box[1] };
}

/**
 * Puts a gradient made for an area of this size at the origin where the area is. With `back`, the
 * area is not in the shape's own coordinates but in those that `back` leads from.
 */
export function placeGradient(
	gradient: VisioFillGradient,
	area: VisioGradientArea,
	[a, b, c, d, e, f]: VisioMatrix = IDENTITY_AFFINE,
): VisioFillGradient {
	const place = (px: number, py: number) => {
		const [x, y] = [px + area.x, py + area.y];
		return [a * x + c * y + e, b * x + d * y + f] as const;
	};
	if (gradient.type === 'linear' && gradient.boundingBoxAngle === undefined)
		return { ...gradient, start: place(...gradient.start), end: place(...gradient.end) };
	if (gradient.type === 'radial' && gradient.coordinateSpace === 'local')
		return { ...gradient, center: place(...gradient.center) };
	return gradient;
}

/** Whether the scene can hold the gradient: an outline can lie far outside its shape. */
export function gradientFits(gradient: VisioFillGradient, pageScale: number): boolean {
	const reach =
		gradient.bounds ??
		(gradient.type === 'linear'
			? gradient.boundingBoxAngle === undefined
				? [...gradient.start, ...gradient.end]
				: []
			: gradient.type === 'radial' && gradient.coordinateSpace
				? [...gradient.center, gradient.radius / 2, (gradient.radiusY ?? 0) / 2]
				: []);
	return reach.every((value) => Math.abs(value) * pageScale <= 20_000);
}

/** A gradient given in shares of a box as the ellipse it is there. */
export function ellipticalGradient(
	gradient: VisioFillGradient,
	{ x, y, width, height }: VisioGradientArea,
): VisioFillGradient {
	if (gradient.type !== 'radial' || gradient.coordinateSpace) return gradient;
	const { center, radius } = gradient;
	return {
		...gradient,
		coordinateSpace: 'local',
		center: [x + center[0] * width, y + center[1] * height],
		radius: radius * width,
		radiusY: radius * height,
	};
}
