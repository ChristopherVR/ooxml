import { expect, test } from 'vitest';
import { CurveArrangement, type CurveShape } from './curve-arrangement';
import { outlineArea, type CurveLoop } from './curve-loops';
import { CurveOffsetError, offsetOutline } from './curve-offset';
import { boxOf, curveContours, distanceBetween, partOf, pointOn } from './curve-piece';

const rectangle = (a: number, b: number, c: number, d: number) =>
	`M ${a} ${b} L ${c} ${b} L ${c} ${d} L ${a} ${d} Z`;
const ellipse = (x: number, y: number, rx: number, ry: number, turn = 0) => {
	const dx = rx * Math.cos(turn),
		dy = rx * Math.sin(turn);
	const arc = `A ${rx} ${ry} ${(turn * 180) / Math.PI} 0 1`;
	return `M ${x + dx} ${y + dy} ${arc} ${x - dx} ${y - dy} ${arc} ${x + dx} ${y + dy} Z`;
};
const shape = (...paths: string[]): CurveShape =>
	paths.flatMap((path) => curveContours(path).map((pieces) => ({ pieces, fill: true })));
const open = (path: string): CurveShape =>
	curveContours(path).map((pieces) => ({ pieces, fill: false }));
const cut = (...shapes: CurveShape[]) => new CurveArrangement(shapes, () => {}, 4000);
const size = (loops: readonly CurveLoop[]) =>
	loops.reduce((sum, loop) => sum + outlineArea(loop), 0);
const both = (inside: readonly boolean[]) => !inside.includes(false);
const any = (inside: readonly boolean[]) => inside.includes(true);
const first = (inside: readonly boolean[]) => inside[0]! && !inside.includes(true, 1);

test('the areas of random outlines add up', () => {
	let seed = 7;
	const random = (low: number, high: number) => {
		seed = (seed * 16807) % 2147483647;
		return low + ((high - low) * seed) / 2147483647;
	};
	const make = (kind: number): CurveShape => {
		const at = () => `${random(0, 4)} ${random(0, 4)}`;
		if (kind === 0) return shape(`M ${at()} L ${at()} L ${at()} Z`);
		if (kind === 1)
			return shape(
				ellipse(random(1, 3), random(1, 3), random(0.3, 2), random(0.3, 2), random(0, 3)),
			);
		return shape(`M ${at()} C ${at()} ${at()} ${at()} Z`);
	};
	for (let round = 0; round < 1500; round++) {
		const a = make(round % 3),
			b = make(Math.floor(round / 3) % 3);
		const [own, other, union, common, rest] = [
			cut(a).area(any),
			cut(b).area(any),
			cut(a, b).area(any),
			cut(a, b).area(both),
			cut(a, b).area(first),
		].map(size) as [number, number, number, number, number];
		expect(union + common, `round ${round}`).toBeCloseTo(own + other, 5);
		expect(rest + common, `round ${round}`).toBeCloseTo(own, 5);
		const faces = cut(a, b).faces().map(size);
		expect(Math.min(...faces)).toBeGreaterThan(0);
		// A Bezier may close in a place that the even-odd rule leaves empty; the faces have that too.
		expect(faces.reduce((sum, face) => sum + face, 0)).toBeGreaterThan(union - 1e-5);
	}
});

test('outlines that lie on each other, touch or hold each other', () => {
	const square = shape(rectangle(0, 0, 2, 2));
	expect(size(cut(square, square).area(any))).toBeCloseTo(4);
	expect(size(cut(square, square).area(both))).toBeCloseTo(4);
	expect(cut(square, square).area(first)).toEqual([]);
	const round = shape(ellipse(1, 1, 1, 1));
	expect(size(cut(round, round, round).area(any))).toBeCloseTo(Math.PI);
	// The circle touches all four sides from the inside: four corners stay.
	expect(cut(square, round).faces()).toHaveLength(5);
	expect(size(cut(square, round).area(first))).toBeCloseTo(4 - Math.PI);
	const ring = cut(square, shape(rectangle(0.5, 0.5, 1, 1))).area(first);
	expect(ring.map(outlineArea)).toEqual([4, -0.25]);
	const [hole] = cut(square, shape(rectangle(0.5, 0.5, 1, 1)))
		.faces()
		.filter((face) => face.length === 2);
	expect(size(hole!)).toBeCloseTo(3.75);
});

test('a quadratic curve is the cubic one that runs the same way', () => {
	const [[piece]] = curveContours('M 1 1 Q 2 5 4 1') as [[Parameters<typeof pointOn>[0]]];
	for (const t of [0, 0.2, 0.5, 0.9, 1]) {
		const [a, b, c] = [(1 - t) ** 2, 2 * t * (1 - t), t * t];
		expect(
			distanceBetween(pointOn(piece, t), { x: a + 2 * b + 4 * c, y: a + 5 * b + c }),
		).toBeLessThan(1e-12);
	}
	expect(size(cut(shape('M 1 1 Q 2 5 4 1 Z')).area(any))).toBeCloseTo(4);
});

test('loose ends and links close nothing in', () => {
	const faces = cut(
		shape(rectangle(1, 1, 2, 2)),
		shape(rectangle(3, 1, 4, 2)),
		open('M 2 1.5 L 3 1.5'),
		open('M 3.5 2 L 3.5 5 L 6 5'),
	).faces();
	expect(faces.map((face) => face.length)).toEqual([1, 1]);
	expect(faces.map(size)).toEqual([1, 1]);
});

test('an outline is cut where others meet it, and one that meets none stays whole', () => {
	const strands = cut(
		shape(ellipse(1, 1, 1, 1)),
		open('M -1 1 L 3 1'),
		shape(rectangle(5, 5, 6, 6)),
	).strands();
	expect(strands.map(({ pieces, closed }) => [pieces.length, closed])).toEqual([
		[1, false],
		[1, false],
		[1, false],
		[1, false],
		[1, false],
		[4, true],
	]);
});

test('the work and the number of crossings are bounded', () => {
	const comb = (turned: boolean) =>
		open(
			`M 0 0 ${Array.from({ length: 1500 }, (_, i) => {
				const across = Math.ceil(i / 2) / 100,
					up = Math.ceil((i + 1) / 2) % 2 ? 10 : 0;
				return `L ${turned ? `${up} ${across}` : `${across} ${up}`}`;
			}).join(' ')}`,
		);
	expect(() => cut(comb(false), comb(true))).toThrow('cross too often');
	let work = 0;
	const counted = new CurveArrangement(
		[shape(rectangle(0, 0, 2, 2)), shape(rectangle(1, 1, 3, 3))],
		() => {
			work++;
		},
		8,
	);
	counted.area(any);
	expect(work).toBeLessThan(500);
	expect(() => new CurveArrangement([comb(false)], () => {}, 100)).toThrow('Too many');
});

test('a part of a piece runs along the piece', () => {
	for (const path of ['M 0 0 L 3 4', 'M 0 0 A 3 2 20 0 1 4 1', 'M 0 0 C 1 3 4 -2 5 1']) {
		const [piece] = curveContours(path)[0]!;
		for (const [a, b] of [
			[0.2, 0.7],
			[0.7, 0.2],
			[0, 1],
			[1, 0],
		] as const)
			for (const t of [0, 0.4, 1])
				expect(
					distanceBetween(pointOn(partOf(piece!, a, b), t), pointOn(piece!, a + (b - a) * t)),
				).toBeLessThan(1e-9);
		const box = boxOf(piece!);
		for (let t = 0; t <= 1; t += 0.05) {
			const p = pointOn(piece!, t);
			expect(p.x).toBeGreaterThanOrEqual(box.minX - 1e-9);
			expect(p.y).toBeLessThanOrEqual(box.maxY + 1e-9);
		}
	}
});

test('an outline at a distance keeps it, and one without room is refused', () => {
	const [square] = curveContours(rectangle(0, 0, 4, 4));
	expect(outlineArea(offsetOutline(square!, 1))).toBeCloseTo(4);
	expect(outlineArea(offsetOutline(square!, -1))).toBeCloseTo(36);
	expect(() => offsetOutline(square!, 2)).toThrow(CurveOffsetError);
	expect(() => offsetOutline(square!, 3)).toThrow(CurveOffsetError);
	const [round] = curveContours(ellipse(0, 0, 3, 2, 0.4));
	for (const distance of [0.5, -0.5])
		for (const piece of offsetOutline(round!, distance))
			for (const t of [0.1, 0.5, 0.8]) {
				const p = pointOn(piece, t);
				let least = Infinity;
				for (const own of round!)
					for (let i = 0; i <= 4000; i++)
						least = Math.min(least, distanceBetween(p, pointOn(own, i / 4000)));
				expect(least).toBeCloseTo(0.5, 3);
			}
	// The tightest bend of this ellipse has a radius of 4/3.
	expect(() => offsetOutline(round!, 1.4)).toThrow(CurveOffsetError);
	// A corner between a line and an arc: at (1.5, sqrt(2.25 - 0.25)) where both move by half an inch.
	const [half] = curveContours('M -2 0 L 2 0 A 2 2 0 0 1 -2 0 Z');
	const inner = offsetOutline(half!, 0.5);
	expect(inner).toHaveLength(2);
	expect(pointOn(inner[0]!, 1).x).toBeCloseTo(Math.sqrt(1.5 ** 2 - 0.5 ** 2));
	expect(pointOn(inner[0]!, 1).y).toBeCloseTo(0.5);
});
