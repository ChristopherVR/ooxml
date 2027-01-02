import { invertAffine } from '../geometry/affine-point';
import type { VisioFillGradient } from '../visio/model';
import { visioRenderedGradientStops } from '../visio/native-gradient-stops';

export const channels = (color: string) =>
	[1, 3, 5].map((at) => parseInt(color.slice(at, at + 2), 16));

/** How far along the blend a point of the shape is, past 1 outside of it. */
function positionAt(gradient: VisioFillGradient, [x, y]: readonly number[]): number {
	if (gradient.type === 'linear') {
		const [dx, dy] = [gradient.end[0] - gradient.start[0], gradient.end[1] - gradient.start[1]];
		const at =
			((x! - gradient.start[0]) * dx + (y! - gradient.start[1]) * dy) / (dx * dx + dy * dy);
		return gradient.inside ? 1 - Math.abs((((at % 2) + 2) % 2) - 1) : at;
	}
	if (gradient.type === 'radial')
		return Math.hypot(x! - gradient.center[0], y! - gradient.center[1]) / gradient.radius;
	const [left, bottom, width, height] = gradient.bounds!;
	const back = gradient.turn && invertAffine(gradient.turn)!;
	const place = back
		? [back[0] * x! + back[2] * y! + back[4], back[1] * x! + back[3] * y! + back[5]]
		: [x!, y!];
	// The tile repeats past its edges.
	const at = [(place[0]! - left) / width, (place[1]! - bottom) / height].map((value) =>
		value === 1 ? 1 : value - Math.floor(value),
	) as [number, number];
	const { points, angle } = gradient.regions.find((region) => {
		const sides = region.points.map(([px, py], index) => {
			const [qx, qy] = region.points[(index + 1) % 3]!;
			return (qx - px) * (at[1] - py) - (qy - py) * (at[0] - px);
		});
		return sides.every((side) => side >= -1e-9) || sides.every((side) => side <= 1e-9);
	})!;
	const [u, v] = at.map((value, axis) => {
		const reach = points.map((point) => point[axis]!);
		return (value - Math.min(...reach)) / (Math.max(...reach) - Math.min(...reach)) - 0.5;
	});
	const turn = (angle * Math.PI) / 180;
	return 0.5 + u! * Math.cos(turn) - v! * Math.sin(turn);
}
/** The color a gradient has at a point of the shape, over white. */
export function gradientColorAt(gradient: VisioFillGradient, at: readonly number[]): number[] {
	const stops = visioRenderedGradientStops(gradient);
	const position = Math.max(
		stops[0]!.offset,
		Math.min(stops.at(-1)!.offset, positionAt(gradient, at)),
	);
	const next = Math.max(
		1,
		stops.findIndex((stop) => stop.offset >= position),
	);
	const [from, to] = [stops[next - 1]!, stops[next]!];
	const share = to.offset > from.offset ? (position - from.offset) / (to.offset - from.offset) : 1;
	const opacity = from.opacity + (to.opacity - from.opacity) * share;
	const end = channels(to.color);
	return channels(from.color).map(
		(value, index) => 255 + (value + (end[index]! - value) * share - 255) * opacity,
	);
}
