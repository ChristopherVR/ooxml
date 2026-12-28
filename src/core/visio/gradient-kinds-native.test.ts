import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { invertAffine } from '../geometry/affine-point';
import type { VisioFillGradient, VisioShape } from './model';
import { visioRenderedGradientStops, visioStrokeGradient } from './native-gradient-stops';
import { parseVsdx } from './parser';
import native from './__fixtures__/gradient-kinds-native.json';

const file = new URL('./__fixtures__/gradient-kinds-native.vsdx', import.meta.url);
const { pages } = await parseVsdx(new Uint8Array(await readFile(file)));
const shapeOf = (name: string): VisioShape =>
	pages[0]!.shapes.find((shape) => shape.name === name)!;
const channels = (color: string) => [1, 3, 5].map((at) => parseInt(color.slice(at, at + 2), 16));

/** How far along the blend a point of the shape is, past 1 outside of it. */
function positionAt(gradient: VisioFillGradient, [x, y]: readonly number[]): number {
	if (gradient.type === 'linear') {
		const [dx, dy] = [gradient.end[0] - gradient.start[0], gradient.end[1] - gradient.start[1]];
		return ((x! - gradient.start[0]) * dx + (y! - gradient.start[1]) * dy) / (dx * dx + dy * dy);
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
function colorAt(gradient: VisioFillGradient, at: readonly number[]): number[] {
	const position = Math.max(0, Math.min(1, positionAt(gradient, at)));
	const stops = visioRenderedGradientStops(gradient);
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

it.each(native.cases.filter(({ name }) => / direction |triangle/.test(name)))(
	'$name is painted as Visio paints it',
	({ name, points, colors }) => {
		const { style } = shapeOf(name);
		const line = name.startsWith('line');
		const gradient = line
			? visioStrokeGradient(style.lineGradient, style.lineWidth)
			: style.fillGradient;
		let worst = 0;
		points.forEach((point, index) => {
			// Beside a fill the gradient ends in the corners, and a rectangular one all along the outline.
			const edges = [0, 1].filter((axis) => [0, axis ? 0.8 : 1].includes(point[axis]!));
			if (/beside/.test(name) && edges.length > (/10/.test(name) ? 0 : 1)) return;
			const drawn = colorAt(gradient!, point);
			const expected = channels(colors[index]!);
			for (const channel of [0, 1, 2])
				worst = Math.max(worst, Math.abs(drawn[channel]! - expected[channel]!));
		});
		// Two pixels of 96 to an inch, where the blend is steepest.
		expect(worst).toBeLessThan(16);
	},
);

it('paints a gradient without enough stops as Visio does', () => {
	const paint = (name: string) => {
		const { fill, fillGradient, linePattern, lineColor, lineGradient, lineOpacity } =
			shapeOf(name).style;
		expect([fillGradient, lineGradient]).toEqual([undefined, undefined]);
		return [fill, linePattern ? lineColor : 'none', lineOpacity];
	};
	expect(paint('line without stops of its own')).toEqual(['#ffff00', '#ffffff', 1]);
	expect(paint('line with one stop').slice(0, 2)).toEqual(['none', 'none']);
	expect(paint('line with one stop, filled').slice(0, 2)).toEqual(['#ffff00', 'none']);
	expect(paint('line with no stop').slice(0, 2)).toEqual(['none', 'none']);
	expect(paint('fill with no stop').slice(0, 2)).toEqual(['none', 'none']);
});
