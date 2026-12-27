import { describe, expect, it } from 'vitest';
import { closedOutline, visioFillOutline } from './fill-outline';

describe('the outline that is filled', () => {
	it.each([
		['one part', 'M 0 0 L 1 0 L 1 1', 'M 0 0 L 1 0 L 1 1'],
		['two sides', 'M 0 0 L 1 0 M 1 1 L 0 1', 'M 0 0 L 1 0 L 1 1 L 0 1 Z'],
		['lines before an ellipse', 'M 0 0 L 9 0 L 9 3 M 6 7 A 2 1 0 1 1 2 7 A 2 1 0 1 1 6 7 Z'],
		['a stray point after an ellipse', 'M 6 7 A 2 1 0 1 1 6 7 Z M 1 1', 'M 6 7 A 2 1 0 1 1 6 7 Z'],
	])(
		'of %s',
		(_name, path, expected = 'M 0 0 L 9 0 L 9 3 Z M 6 7 A 2 1 0 1 1 2 7 A 2 1 0 1 1 6 7 Z') => {
			expect(visioFillOutline(path)).toBe(expected);
		},
	);
	it('goes on from the start of an ellipse', () => {
		const ellipse = 'M 6 7 A 2 1 0 1 1 6 7 Z';
		expect(visioFillOutline(`${ellipse} M 0 0 L 9 0`)).toBe(`${ellipse} M 6 7 L 0 0 L 9 0 Z`);
		expect(visioFillOutline(`${ellipse} L 0 0 L 9 0 M 1 1`)).toBe(
			`${ellipse} M 6 7 L 0 0 L 9 0 L 1 1 Z`,
		);
	});
	it('leaves no edge between two closed parts, and the triangle between three', () => {
		const at = (x: number, y: number) => `M ${x} ${y} L ${x + 1} ${y} L ${x} ${y + 1} L ${x} ${y}`;
		expect(visioFillOutline(`${at(0, 0)} ${at(5, 5)}`)).toBe(`${at(0, 0)} Z ${at(5, 5)} Z`);
		expect(visioFillOutline(`${at(0, 0)} ${at(5, 0)} ${at(0, 5)}`)).toBe(
			`${at(0, 0)} Z ${at(5, 0)} Z ${at(0, 5)} Z M 0 0 L 5 0 L 0 5 Z`,
		);
	});
	it('takes time in line with the number of parts', () => {
		const parts = Array.from({ length: 50_000 }, (_, i) => `M ${i} 0 L ${i} 1`).join(' ');
		expect(visioFillOutline(parts).match(/M/g)).toHaveLength(1);
	});
	it('is closed for a glow only where it is open', () => {
		expect(closedOutline('M 0 0 L 1 0 L 1 1 M 5 5 L 6 5 L 5 5')).toBe(
			'M 0 0 L 1 0 L 1 1 Z M 5 5 L 6 5 L 5 5',
		);
		expect(closedOutline('M 0 0 L 1 0 Z')).toBe('M 0 0 L 1 0 Z');
	});
});
