import { describe, expect, it } from 'vitest';

import { isNumberInRange, isTextInRange, withGeometryInRange } from './number-ranges';

describe('number ranges of a model', () => {
	it('takes the largest numbers a file can state', () => {
		for (const [field, value] of [
			['strokeWidth', 27_273_042_329_600],
			['offsetEmu', -27_273_042_329_600],
			['autoNumStartAt', 32_767],
			['fontSize', (4000 * 96) / 72],
			['opacity', 0.5],
			['repeatCount', Infinity],
		] as const) {
			expect(isNumberInRange(field, value), field).toBe(true);
		}
	});

	it('refuses numbers no file can state', () => {
		for (const [field, value] of [
			['strokeWidth', 1e15],
			['strokeWidth', Infinity],
			['strokeWidth', Number.NaN],
			['autoNumStartAt', 32_768],
			['autoNumStartAt', -1],
			['fontSize', 1e6],
			['fontSize', -1],
			['repeatCount', -1],
		] as const) {
			expect(isNumberInRange(field, value), `${field} ${value}`).toBe(false);
		}
	});

	it('leaves data of a chart and limits of a diagram as they are', () => {
		for (const [field, value] of [
			['values', 1e300],
			['values', Number.NaN],
			['bubbleSizes', 1e300],
			['value', Infinity],
		] as const) {
			expect(isNumberInRange(field, value), `${field} ${value}`).toBe(true);
		}
	});

	it('reads a number that is written as text, and no word', () => {
		expect(isTextInRange('strokeWidth', '12px')).toBe(true);
		expect(isTextInRange('strokeWidth', '1e300px')).toBe(false);
		expect(isTextInRange('connectorEndArrowWidth', 'med')).toBe(true);
		expect(isTextInRange('text', '1e300')).toBe(true);
	});

	it('puts a box that is out of range at 0 and takes its turn away', () => {
		const refused: string[] = [];
		const element = { id: 'a', x: 1e30, y: 5, width: Number.NaN, height: 3, rotation: 1e9 };
		const next = withGeometryInRange(element, (field) => refused.push(field));
		expect(next).toEqual({ id: 'a', x: 0, y: 5, width: 0, height: 3 });
		expect(refused.sort()).toEqual(['rotation', 'width', 'x']);
		const fine = { x: -5, y: 5, width: 1e9, height: 3, rotation: -720 };
		expect(withGeometryInRange(fine)).toBe(fine);
	});
});
