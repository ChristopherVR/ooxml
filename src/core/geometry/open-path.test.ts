import { describe, expect, it } from 'vitest';
import {
	openPathBetween,
	openPathCircleCrossing,
	openPathData,
	openPathPieces,
	openPathPoint,
	openPathTrimmed,
} from './open-path';

describe('open path pieces', () => {
	it('reads lines, cubics, quadratics and arcs as absolute pieces', () => {
		const pieces = openPathPieces('M 0 0 l 1 0 Q 2 0 2 1 A 1 1 0 0 1 3 2')!;
		expect(pieces[0]).toEqual({ from: [0, 0], to: [1, 0], move: true });
		expect(pieces[1]!.controls).toBeDefined();
		expect(pieces.at(-1)!.to).toEqual([3, 2]);
	});
	it.each(['M 0 0 L 1 0 Z', 'L 1 0', 'M 0 0', 'M 0 0 L Infinity 0', 'M 0 0 L 1'])(
		'rejects %s',
		(d) => expect(openPathPieces(d)).toBeUndefined(),
	);
	it('finds the crossing nearest each end and stays in that end subpath', () => {
		const pieces = openPathPieces('M 0 0 L 1 0 L 1 1')!;
		const end = openPathCircleCrossing(pieces, 'end', 0.5);
		expect(end).toMatchObject({ piece: 1 });
		if (end === 'inside') throw new Error('crossing expected');
		expect(end.point[0]).toBe(1);
		expect(end.point[1]).toBeCloseTo(0.5, 12);
		const start = openPathCircleCrossing(pieces, 'start', 1.2);
		if (start === 'inside') throw new Error('crossing expected');
		expect(Math.hypot(...start.point)).toBeCloseTo(1.2, 12);
		expect(openPathCircleCrossing(pieces, 'end', 0.5, 0)).toBe('inside');
		const gap = openPathPieces('M 0 0 L 2 0 M 2.1 0 L 2.2 0')!;
		expect(openPathCircleCrossing(gap, 'end', 0.5)).toBe('inside');
	});
	it('slices a cubic without changing its shape', () => {
		const pieces = openPathPieces('M 0 0 C 0 1 1 1 1 0')!;
		const start = { piece: 0, t: 0.25, point: openPathPoint(pieces[0]!, 0.25) };
		const end = { piece: 0, t: 0.75, point: openPathPoint(pieces[0]!, 0.75) };
		const [part] = openPathBetween(pieces, start, end);
		for (const s of [0, 0.3, 0.5, 1]) {
			const [x, y] = openPathPoint(part!, s);
			const [ex, ey] = openPathPoint(pieces[0]!, 0.25 + s * 0.5);
			expect(x).toBeCloseTo(ex, 12);
			expect(y).toBeCloseTo(ey, 12);
		}
		expect(openPathData([part!])).toMatch(/^M 0\.1\d+ 0\.5\d+ C /);
	});
});

describe('openPathTrimmed', () => {
	it('copies the commands it keeps whole and rewrites only the cut ones', () => {
		const d = 'M 0 0 L 1 0 A 0.1 0.1 0 0 1 1.2 0 L 3 0 L 3 2';
		const pieces = openPathPieces(d)!;
		const end = openPathCircleCrossing(pieces, 'end', 0.5);
		const start = openPathCircleCrossing(pieces, 'start', 0.25);
		if (end === 'inside' || start === 'inside') throw new Error('crossing expected');
		expect(openPathTrimmed(d, pieces, start, end)).toBe(
			'M 0.25 0 L 1 0 A 0.1 0.1 0 0 1 1.2 0 L 3 0 L 3 1.5',
		);
		expect(openPathTrimmed(d, pieces, undefined, undefined)).toBe(d);
	});
	it('keeps move-to gaps and cuts inside a curve command', () => {
		const d = 'M 0 0 L 1 0 M 1.5 0 C 2 0 2.5 0.5 2.5 1';
		const pieces = openPathPieces(d)!;
		const end = openPathCircleCrossing(pieces, 'end', 0.3);
		if (end === 'inside') throw new Error('crossing expected');
		expect(openPathTrimmed(d, pieces, undefined, end)).toMatch(/^M 0 0 L 1 0 M 1\.5 0 C [^MLCA]+$/);
	});
});
