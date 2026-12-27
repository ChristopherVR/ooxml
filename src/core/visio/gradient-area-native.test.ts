import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { visioGradientArea } from './gradient-area';
import type {
	VisioFillGradient,
	VisioGeometry,
	VisioRegionGradient,
	VisioShape,
	VisioStyle,
} from './model';
import { visioRenderedGradientStops, visioStrokeGradient } from './native-gradient-stops';
import { editVsdx } from './edit';
import { parseVsdx } from './parser';
import { joinVisioBoxes, visioPathBox, type VisioBox } from './ui/path-box';
import { composeAffine, IDENTITY_AFFINE } from '../geometry/affine';
import sections from './__fixtures__/gradient-sections-native.json';
import native from './__fixtures__/gradient-area-native.json';

const channels = (color: string) =>
	[1, 3, 5].map((index) => parseInt(color.slice(index, index + 2), 16));

type Point = readonly number[];

/** How far a point is along the triangle it is in of a rectangular gradient that fills `box`. */
function regionPosition(gradient: VisioRegionGradient, [x, y]: Point, box: VisioBox): number {
	const at = [(x! - box[0]) / (box[2] - box[0]), (y! - box[1]) / (box[3] - box[1])] as const;
	const { points, angle } = gradient.regions.find((region) => {
		const sides = region.points.map(([px, py], index) => {
			const [qx, qy] = region.points[(index + 1) % 3]!;
			return (qx - px) * (at[1] - py) - (qy - py) * (at[0] - px);
		});
		return sides.every((side) => side >= -1e-9) || sides.every((side) => side <= 1e-9);
	})!;
	// Each triangle has a gradient over its own bounds, turned clockwise about their centre.
	const [u, v] = at.map((value, axis) => {
		const reach = points.map((point) => point[axis]!);
		return (value - Math.min(...reach)) / (Math.max(...reach) - Math.min(...reach)) - 0.5;
	});
	const turn = (angle * Math.PI) / 180;
	return 0.5 + u! * Math.cos(turn) - v! * Math.sin(turn);
}

/** The colour a gradient has at a point of the shape, in local inches. */
function colorAt(gradient: VisioFillGradient, at: Point, box?: VisioBox): number[] {
	const [x, y] = at;
	let position: number;
	if (gradient.type === 'linear') {
		const [dx, dy] = [gradient.end[0] - gradient.start[0], gradient.end[1] - gradient.start[1]];
		position =
			((x! - gradient.start[0]) * dx + (y! - gradient.start[1]) * dy) / (dx * dx + dy * dy);
	} else if (gradient.type === 'radial') {
		expect(gradient.coordinateSpace).toBe('local');
		const { center, radius, radiusY = radius } = gradient;
		position = Math.hypot((x! - center[0]) / radius, (y! - center[1]) / radiusY);
	} else position = regionPosition(gradient, at, box!);
	position = Math.max(0, Math.min(1, position));
	const stops = visioRenderedGradientStops(gradient);
	const next = Math.max(
		1,
		stops.findIndex((stop) => stop.offset >= position),
	);
	const [from, to] = [stops[next - 1]!, stops[next]!];
	const share = to.offset > from.offset ? (position - from.offset) / (to.offset - from.offset) : 1;
	const end = channels(to.color);
	return channels(from.color).map((value, index) => value + (end[index]! - value) * share);
}

const everyShape = (shapes: readonly VisioShape[]): VisioShape[] =>
	shapes.flatMap((shape) => [shape, ...everyShape(shape.children)]);

/**
 * The classic patterns follow Visio's SVG export here. Its PNG export, which was measured, spans the
 * same area but blends the colours like a saved gradient, and ends a radial one at the sides.
 */
function asMeasured({ fillGradient, fillPatternIndex = 1 }: VisioStyle): VisioFillGradient {
	const gradient = fillGradient!;
	if (fillPatternIndex < 25) return gradient;
	if (gradient.type !== 'radial') return { ...gradient, interpolation: 'sigma-gamma22' };
	const ends = fillPatternIndex === 40 ? 0.5 / 0.73 : 1 / 1.4;
	return { ...gradient, radius: gradient.radius * ends, radiusY: gradient.radiusY! * ends };
}

it('counts the sections Visio counts, and keeps upright gradients upright in groups', async () => {
	const url = new URL('./__fixtures__/gradient-sections-native.vsdx', import.meta.url);
	const { pages } = await parseVsdx(new Uint8Array(readFileSync(url)));
	const shapes = everyShape(pages[0]!.shapes);
	for (const [name, samples] of Object.entries(sections)) {
		const { style, geometry } = shapes.find((shape) => shape.nameU === name)!;
		const gradient = style.lineGradient
			? visioStrokeGradient(style.lineGradient, style.lineWidth)
			: asMeasured(style);
		let box: VisioBox | undefined;
		for (const { path, fill } of geometry)
			if (fill) box = joinVisioBoxes(box, visioPathBox(path, IDENTITY_AFFINE)!);
		for (const { at, color } of samples)
			colorAt(gradient!, at, box).forEach((value, index) =>
				expect(Math.abs(value - channels(color)[index]!), `${name} at ${at}`).toBeLessThan(10),
			);
	}
});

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
		{
			type: 'linear',
			start: [0, 1],
			end: [1, 1],
			boundingBoxAngle: -45,
			bounds: [10, 20, 4, 2],
			stops: [],
		},
		0.2,
		[1, 1],
	);
	if (gradient?.type !== 'linear') throw new Error('Expected a linear gradient');
	[10.4, 22.6].forEach((value, axis) => expect(gradient.start[axis]).toBeCloseTo(value));
	[13.6, 19.4].forEach((value, axis) => expect(gradient.end[axis]).toBeCloseTo(value));
});

it('keeps an upright gradient upright when an edit turns its group', async () => {
	const url = new URL('./__fixtures__/gradient-sections-native.vsdx', import.meta.url);
	const bytes = new Uint8Array(readFileSync(url));
	/** Where the gradient of the member runs on the page, and how long it is. */
	const onPage = async (file: Uint8Array) => {
		const { shapes, id } = (await parseVsdx(file)).pages[0]!;
		const group = shapes.find((shape) => shape.nameU === 'upright, turned group (group)')!;
		const [member] = group.children;
		const gradient = member!.style.fillGradient;
		if (gradient?.type !== 'linear') throw new Error('Expected a linear gradient');
		const [a, b, c, d] = composeAffine(group.transform, member!.transform);
		const [x, y] = [gradient.end[0] - gradient.start[0], gradient.end[1] - gradient.start[1]];
		const run = [a * x + c * y, b * x + d * y] as const;
		return {
			group: group.id,
			page: id,
			angle: Math.atan2(run[1], run[0]),
			length: Math.hypot(...run),
		};
	};
	const before = await onPage(bytes);
	expect(before.angle).toBeCloseTo((-20 * Math.PI) / 180, 6);
	const edited = await editVsdx(bytes, [
		{ type: 'rotate-shape', pageId: before.page, shapeId: before.group, angle: 0 },
	]);
	const after = await onPage(edited.bytes);
	expect(after.angle).toBeCloseTo(before.angle, 6);
	// The outline is .9 by .6 inches again, so the gradient is as long as in a shape that is not turned.
	const angle = (20 * Math.PI) / 180;
	expect(after.length).toBeCloseTo(0.9 * Math.cos(angle) + 0.6 * Math.sin(angle), 6);
	expect(after.length).not.toBeCloseTo(before.length, 2);
});
