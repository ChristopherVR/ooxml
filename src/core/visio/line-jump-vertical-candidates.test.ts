import { describe, expect, it } from 'vitest';
import { VerticalJumpCandidates } from './line-jump-vertical-candidates';

describe('vertical line-jump candidate windows', () => {
	it('visits one candidate per lane instead of scanning every vertical in stacked lanes', () => {
		for (const stack of [true, false]) {
			const lanes = Array.from({ length: 800 }, (_, i) => ({
				ax: stack ? 2 : 6 * i + 2,
				minY: 4 * i + 1,
				maxY: 4 * i + 3,
			}));
			const index = new VerticalJumpCandidates(lanes);
			let visited = 0;
			lanes.forEach((lane, i) => {
				const y = 4 * i + 2;
				const { segments, start, end } = index.window({
					minX: lane.ax - 2,
					maxX: lane.ax + 2,
					minY: y,
					maxY: y,
				});
				expect(segments.slice(start, end)).toEqual([lane]);
				visited += end - start;
			});
			expect(visited).toBe(800);
		}
	});

	it('does not drop long overlaps, boundaries, or sparse X windows', () => {
		const segments = [
			...Array.from({ length: 100 }, (_, i) => ({
				ax: i % 3,
				minY: i * 4,
				maxY: i * 4 + (i === 0 ? 800 : 3),
			})),
			{ ax: 9, minY: 39, maxY: 42 },
		].sort((a, b) => a.ax - b.ax);
		const index = new VerticalJumpCandidates(segments);
		for (let y = -1; y <= 800; y += 3) {
			for (const [minX, maxX] of [
				[0, 2],
				[0, 9],
				[8, 10],
				[10, 11],
			]) {
				const query = { minX: minX!, maxX: maxX!, minY: y, maxY: y + 1 };
				const overlaps = (s: (typeof segments)[number]) =>
					s.ax >= query.minX && s.ax <= query.maxX && s.minY <= query.maxY && s.maxY >= query.minY;
				const range = index.window(query);
				const expected = segments.filter(overlaps);
				expect(new Set(range.segments.slice(range.start, range.end).filter(overlaps))).toEqual(
					new Set(expected),
				);
			}
		}
	});
});
