import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { visioGradientArea } from './gradient-area';
import type { VisioFillGradient, VisioGeometry } from './model';
import { visioStrokeGradient } from './native-gradient-stops';
import { parseVsdx } from './parser';
import native from './__fixtures__/gradient-area-native.json';

const channels = (color: string) =>
	[1, 3, 5].map((index) => parseInt(color.slice(index, index + 2), 16));

/** The colour a gradient has at a point of the shape, in local inches. */
function colorAt(gradient: VisioFillGradient, [x, y]: readonly number[]): number[] {
	let position: number;
	if (gradient.type === 'linear') {
		const [dx, dy] = [gradient.end[0] - gradient.start[0], gradient.end[1] - gradient.start[1]];
		position =
			((x! - gradient.start[0]) * dx + (y! - gradient.start[1]) * dy) / (dx * dx + dy * dy);
	} else if (gradient.type === 'radial') {
		expect(gradient.coordinateSpace).toBe('local');
		position = Math.hypot(x! - gradient.center[0], y! - gradient.center[1]) / gradient.radius;
	} else throw new Error('Expected a linear or radial gradient');
	position = Math.max(0, Math.min(1, position));
	const next = gradient.stops.findIndex((stop) => stop.offset >= position);
	const [from, to] = [gradient.stops[Math.max(0, next - 1)]!, gradient.stops[next]!];
	const share = to === from ? 0 : (position - from.offset) / (to.offset - from.offset);
	const end = channels(to.color);
	return channels(from.color).map((value, index) => value + (end[index]! - value) * share);
}

it('spans a gradient over the painted outline, as Visio does', async () => {
	const url = new URL('./__fixtures__/gradient-area-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));
	for (const [name, samples] of Object.entries(native)) {
		const { style } = pages[0]!.shapes.find((shape) => shape.nameU === name)!;
		const gradient =
			name === 'line'
				? visioStrokeGradient(style.lineGradient, style.lineWidth)
				: style.fillGradient;
		for (const { at, color } of samples)
			colorAt(gradient!, at).forEach((value, index) =>
				expect(Math.abs(value - channels(color)[index]!), `${name} at ${at}`).toBeLessThan(8),
			);
	}
});

const outline = (path: string, fill = true): VisioGeometry => ({ path, fill, stroke: !fill });

it('measures curves by their outline and falls back to the size of the shape', () => {
	const circle = outline('M 3 1 A 1 1 0 0 1 1 1 A 1 1 0 0 1 3 1 Z');
	const area = visioGradientArea([circle, outline('M 0 0 L 9 9', false)], 'fill', 5, 5);
	expect(area.x).toBeCloseTo(1, 9);
	expect(area.y).toBeCloseTo(0, 3);
	expect(area.width).toBeCloseTo(2, 9);
	expect(area.height).toBeCloseTo(2, 3);
	expect(visioGradientArea([circle], 'stroke', 5, 4)).toEqual({ x: 0, y: 0, width: 5, height: 4 });
	const rounded = outline('M 0 0 L 1.0000003 0 L 1.0000003 2 L 0 2 Z');
	expect(visioGradientArea([rounded], 'fill', 1, 2)).toEqual({ x: 0, y: 0, width: 1, height: 2 });
});

it('places a slanted line gradient over an outline that does not start at the origin', () => {
	const gradient = visioStrokeGradient(
		{ type: 'linear', start: [0, 1], end: [1, 1], boundingBoxAngle: -45, stops: [] },
		0.2,
		[4, 2, 10, 20],
	);
	if (gradient?.type !== 'linear') throw new Error('Expected a linear gradient');
	[10.4, 22.6].forEach((value, axis) => expect(gradient.start[axis]).toBeCloseTo(value));
	[13.6, 19.4].forEach((value, axis) => expect(gradient.end[axis]).toBeCloseTo(value));
});
