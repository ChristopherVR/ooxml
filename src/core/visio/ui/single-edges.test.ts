import { describe, expect, it } from 'vitest';
import { singleEdges } from './single-edges';

const box = (left: number, bottom: number, right: number, top: number) =>
	`M ${left} ${bottom} L ${right} ${bottom} L ${right} ${top} L ${left} ${top} L ${left} ${bottom}`;
/** The edges of path data, rounded and in order. */
const edges = (path: string | undefined) =>
	path
		?.split('M ')
		.slice(1)
		.map((edge) => {
			const [x, y, toX, toY] = edge
				.split(/ L | /)
				.map((value) => Number(Number(value).toFixed(6)) + 0);
			return [x, y, toX, toY].join(' ');
		})
		.sort();

describe('edges that lie on each other', () => {
	it('are not looked for where there are none', () => {
		expect(singleEdges(box(0, 0, 1, 1))).toBeUndefined();
		expect(singleEdges(`${box(0, 0, 1, 1)} Z ${box(0.2, 0.2, 0.8, 0.8)} Z`)).toBeUndefined();
		// They touch in a corner only.
		expect(singleEdges(`${box(0, 0, 1, 1)} ${box(1, 1, 2, 2)}`)).toBeUndefined();
		// Relative commands are not read.
		expect(singleEdges('M 0 0 l 1 0 l -1 0')).toBeUndefined();
	});
	it('are left out in pairs, and only as far as they lie on each other', () => {
		expect(singleEdges(`${box(0, 0, 1, 1)} ${box(0, 0, 1, 1)}`)).toBe('');
		expect(edges(singleEdges(`${box(0, 0, 1, 1)} ${box(1, 0.2, 2, 0.8)}`))).toEqual(
			[
				'0 0 1 0',
				'0 0 0 1',
				'0 1 1 1',
				'1 0 1 0.2',
				'1 0.8 1 1',
				'1 0.2 2 0.2',
				'1 0.8 2 0.8',
				'2 0.2 2 0.8',
			].sort(),
		);
		// Three times is as good as once.
		const one = box(0, 0, 1, 1);
		expect(edges(singleEdges(`${one} ${one} ${one}`))).toHaveLength(4);
	});
	it('are found at any angle and in either direction, also on the side that Z closes', () => {
		for (let turn = 0; turn < 24; turn++) {
			const angle = (turn * Math.PI) / 12;
			const at = (x: number, y: number) =>
				`${x * Math.cos(angle) - y * Math.sin(angle) + 3} ${x * Math.sin(angle) + y * Math.cos(angle) - 5}`;
			const one = `M ${at(0, 0)} L ${at(1, 0)} L ${at(1, 1)} L ${at(0, 1)} Z`,
				next = `M ${at(1, 0)} L ${at(1, 1)} L ${at(2, 1)} L ${at(2, 0)} Z`;
			// Of eight sides, the two that touch are gone.
			expect(edges(singleEdges(`${one} ${next}`)), `${turn}`).toHaveLength(6);
		}
	});
	it('keep the curves beside them', () => {
		const path = singleEdges('M 0 0 L 1 0 A 1 1 0 0 1 0 1 L 0 0 L 0 1 L 0 0 Z')!;
		expect(path).toContain('M 1 0 A 1 1 0 0 1 0 1');
		expect(path.match(/M/g)).toHaveLength(3);
	});
	it('are found among very many in time that hardly grows faster than their number', () => {
		const many = Array.from({ length: 100_000 }, (_, i) => `L ${i % 2} ${(i * 7) % 1000}`).join(
			' ',
		);
		const started = performance.now();
		expect(singleEdges(`M 0 0 ${many} Z`)).toBeDefined();
		expect(performance.now() - started).toBeLessThan(3000);
	});
});
