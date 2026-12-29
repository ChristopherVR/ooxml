import { describe, expect, it } from 'vitest';
import type { VisioMatrix, VisioShape } from '../model';
import { solidRender } from '../scene-3d';
import { demoDocument } from './demo-document';
import { bluntLineEnds } from './glow-ends';
import {
	castsWhole,
	COPY_RING,
	drawnBoxes,
	placedShadow,
	shadowGradient,
	shadowHatch,
	type MeasuredShape,
} from './effect-boxes';

const IDENTITY: VisioMatrix = [1, 0, 0, 1, 0, 0];
/** A square of an inch without a line or text. */
function square(id: string, x: number, more: Partial<VisioShape> = {}): VisioShape {
	const shape = structuredClone(demoDocument.pages[0]!.shapes[0]!);
	return {
		...shape,
		id,
		width: 1,
		height: 1,
		children: [],
		transform: [1, 0, 0, 1, x, 0],
		geometry: [{ path: 'M 0 0 L 1 0 L 1 1 L 0 1 Z', fill: true, stroke: true }],
		text: { ...shape.text, plainText: '' },
		style: { lineWidth: 0 } as VisioShape['style'],
		...more,
	};
}
const drawn = (...shapes: [VisioShape, Partial<MeasuredShape>?][]) =>
	new Map(shapes.map(([shape, more]) => [shape, { shown: true, ...more } as MeasuredShape]));
const rounded = (box: readonly number[] | undefined) => box?.map((value) => +value.toFixed(6));

describe('the boxes of what was drawn', () => {
	it('hold the line and the arrowheads, and the members that were drawn', () => {
		const line = { lineWidth: 0.2 } as VisioShape['style'];
		const [one, two, gone] = [square('1', 2, { style: line }), square('2', 4), square('3', 9)];
		const group = square('g', 0, { kind: 'group', geometry: [], children: [one, two, gone] });
		const boxes = drawnBoxes(group, IDENTITY, drawn([group, { shown: false }], [one], [two]));
		expect(rounded(boxes.outline)).toEqual([1.9, -0.1, 5, 1.1]);
		expect(rounded(boxes.painted)).toEqual([1.9, -0.1, 5, 1.1]);
		const alone = drawnBoxes(two, IDENTITY, drawn([two, { reach: 0.5 }]));
		expect(rounded(alone.outline)).toEqual([-0.5, -0.5, 1.5, 1.5]);
	});
	it('hold the effects in what is painted only', () => {
		const effects = {
			lineWidth: 0,
			glow: { color: '#f00', opacity: 1, size: 0.25 },
			shadow: { color: '#000', opacity: 1, offsetX: 1, offsetY: 0, blur: 0.1 },
			reflection: { opacity: 1, size: 0.5, distance: 0.5, blur: 0 },
		} as unknown as VisioShape['style'];
		const shape = square('1', 0, { style: effects });
		const { outline, painted } = drawnBoxes(shape, IDENTITY, drawn([shape]));
		expect(rounded(outline)).toEqual([0, 0, 1, 1]);
		expect(rounded(painted)).toEqual([-0.25, -1.5, 2.35, 1.35]);
	});
	it('scale and slant a shadow about the box it is cast from, and leave an inner one inside', () => {
		const at = (more: object) => {
			const shadow = { color: '#000', opacity: 1, offsetX: 2, offsetY: 0, blur: 0, ...more };
			const style = { lineWidth: 0, shadow } as unknown as VisioShape['style'];
			const shape = square('1', 0, { style });
			return rounded(drawnBoxes(shape, IDENTITY, drawn([shape])).painted);
		};
		expect(at({ scale: 2 })).toEqual([0, -0.5, 3.5, 1.5]);
		expect(at({ oblique: Math.PI / 6 })).toEqual([0, 0, 3.5, 1]);
		expect(at({ oblique: Math.PI, scale: 0.5 })).toEqual([0, -0.5, 3, 1]);
		expect(at({ inner: true })).toEqual([0, 0, 1, 1]);
	});
	it('are measured once, and are none for what was not drawn', () => {
		const shape = square('1', 0);
		const all = drawn([shape]);
		expect(drawnBoxes(shape, IDENTITY, all)).toBe(drawnBoxes(shape, [2, 0, 0, 2, 0, 0], all));
		expect(drawnBoxes(shape, IDENTITY, new Map())).toEqual({});
	});
});

describe('what a shadow needs', () => {
	const shadow = { color: '#000', opacity: 1, offsetX: 0.5, offsetY: -0.25, blur: 0.4 };
	it('falls the same way on the page however the shape is turned', () => {
		const turned: VisioMatrix = [0, 2, -2, 0, 7, 7];
		const { x, y, blur } = placedShadow(turned, shadow)!;
		expect(turned[0] * x + turned[2] * y).toBeCloseTo(0.5, 9);
		expect(turned[1] * x + turned[3] * y).toBeCloseTo(-0.25, 9);
		expect(blur).toBeCloseTo(0.2, 9);
		expect(placedShadow([1, 0, 0, 0, 0, 0], shadow)).toBeUndefined();
	});
	it('allows for the projected offset of a shadow in the group effect box', () => {
		const shape = square('1', 0);
		const world: VisioMatrix = [0, 2, -2, 0, 0, 0];
		const cast = { ...shadow, blur: 0 };
		shape.style.shadow = cast;
		shape.style.bevel = { type: 5, width: 0.2, height: 0.2 };
		shape.style.extrusion = { depth: 0.3, color: '#444444' };
		shape.style.rotation3d = { x: Math.PI / 2, y: 0, z: 0, perspective: 0, keepTextFlat: false };
		const solid = solidRender(shape, world)!;
		const at = placedShadow(world, cast, { shape, solid })!;
		// The quarter turn maps the whole half inch of depth onto the page's y axis.
		expect(at.offsetX).toBeCloseTo(0.5);
		expect(at.offsetY).toBeCloseTo(0.5);
		const { painted, outline } = drawnBoxes(
			shape,
			world,
			drawn([shape, { bounds: solid.bounds, shadow: at }]),
		);
		expect(painted![3]).toBeCloseTo(outline![3] + 0.5);
		const inner = { ...cast, inner: true } as const;
		expect(placedShadow(world, inner, { shape, solid })).toEqual(placedShadow(world, inner));
	});
	it('keeps the hatch of a shadow, with the opacity it has on average', () => {
		const style = (front: number, back: number) =>
			({
				fillPattern: {},
				fillPatternIndex: 6,
				fillForegroundOpacity: front,
				fillBackgroundOpacity: back,
			}) as unknown as Parameters<typeof shadowHatch>[0];
		// One row in eight, or the seven others.
		expect(shadowHatch(style(1, 0), '#c00000')!.even).toBe('#c0000020');
		expect(shadowHatch(style(0, 1), '#c00000')!.even).toBe('#c00000df');
		expect(shadowHatch(style(0.5, 0.5), '#c00000')).toBeUndefined();
		expect(shadowHatch({ ...style(1, 0), fillPatternIndex: 254 }, '#c00000')).toBeUndefined();
	});
	it('keeps the strength of a gradient in one colour', () => {
		const gradient = {
			stops: [
				{ position: 0, color: '#f00', opacity: 1 },
				{ position: 1, color: '#0f0', opacity: 0.5 },
			],
		} as unknown as NonNullable<Parameters<typeof shadowGradient>[0]>;
		expect(shadowGradient(gradient, '#000')?.stops).toMatchObject([
			{ color: '#000', opacity: 1 },
			{ color: '#000', opacity: 0.5 },
		]);
		const even = { ...gradient, stops: gradient.stops.slice(0, 1) };
		expect(shadowGradient(even, '#000')).toBeUndefined();
	});
});

it('finds both ends of every open part of a line', () => {
	const { edges, squares } = bluntLineEnds('M 0 0 L 2 0 M 5 0 L 5 3', 0.5, 0);
	expect(edges.match(/M/g)).toHaveLength(4);
	expect(edges).toContain('M 0 0.25 L 0 -0.25');
	expect(squares).toBe('');
	expect(bluntLineEnds('M 0 0 L 2 0', 0.5, 0.25).squares.match(/M/g)).toHaveLength(2);
});

it('finds both ends of every dash', () => {
	const { line, edges } = bluntLineEnds('M 0 0 L 3 0', 0.5, 0, [1, 1]);
	expect(line).toBe('M 0 0 L 1 0 M 2 0 L 3 0');
	expect(edges.match(/M/g)).toHaveLength(4);
	// Too many to cut are one line.
	expect(bluntLineEnds('M 0 0 L 30 0', 0.5, 0, [1e-4, 1e-4]).line).toBe('M 0 0 L 30 0');
});

it('puts copies of a picture around it, and closer in', () => {
	const reach = COPY_RING.map(([x, y]) => Math.hypot(x, y));
	expect(reach.filter((value) => Math.abs(value - 1) < 1e-9)).toHaveLength(12);
	expect(reach.filter((value) => Math.abs(value - 0.5) < 1e-9)).toHaveLength(5);
});

it('casts the shadow of a whole group for its own geometry only with another effect', () => {
	const shadow = { color: '#000' };
	const cast = (style: object, more: Partial<VisioShape> = {}) =>
		castsWhole(square('1', 0, { kind: 'group', style: style as VisioShape['style'], ...more }));
	expect(cast({ shadow })).toBe(false);
	expect(cast({ shadow: { ...shadow, group: true } })).toBe(true);
	expect(cast({ shadow, glow: {} })).toBe(true);
	expect(cast({ shadow, glow: {} }, { geometry: [] })).toBe(false);
	expect(cast({ glow: {} })).toBe(false);
});
