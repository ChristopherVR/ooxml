import { describe, expect, it } from 'vitest';
import type { DrawingColor } from '../drawingml/index';
import { drawingPaint, integer } from './theme-color';

const srgb = (value: string, ...transforms: [string, string][]): DrawingColor => ({
	kind: 'srgb',
	value,
	transforms: transforms.map(([name, val]) => ({ name, value: val })),
});

describe('integer', () => {
	it('reads one to six ASCII digits and nothing else', () => {
		expect(integer('0')).toBe(0);
		expect(integer('65534')).toBe(65534);
		expect(integer('100000')).toBe(100000);
		for (const value of ['', null, undefined, '1234567', '-1', '+1', '1.5', ' 1', '1 ', '1e3', '٣'])
			expect(integer(value)).toBeUndefined();
	});
});

describe('drawingPaint', () => {
	it('resolves a source once per colour map and placeholder, and hands out copies', () => {
		const scheme: DrawingColor = { kind: 'scheme', value: 'accent1', transforms: [] };
		const first = new Map([['accent1', srgb('336699')]]);
		const second = new Map([['accent1', srgb('cc0000')]]);
		const paint = drawingPaint(scheme, first);
		expect(paint).toEqual({ color: '#336699', opacity: 1 });
		paint!.color = '#000000';
		expect(drawingPaint(scheme, first)).toEqual({ color: '#336699', opacity: 1 });
		expect(drawingPaint(scheme, second)?.color).toBe('#cc0000');
	});

	it('keys the placeholder colour a phClr reference takes', () => {
		const placeholder: DrawingColor = { kind: 'scheme', value: 'phClr', transforms: [] };
		const colors = new Map<string, DrawingColor>();
		expect(drawingPaint(placeholder, colors, '#112233')?.color).toBe('#112233');
		expect(drawingPaint(placeholder, colors, '#445566')?.color).toBe('#445566');
		expect(drawingPaint(placeholder, colors)).toBeUndefined();
	});

	it('remembers a colour it cannot resolve as unresolved', () => {
		const unsupported = srgb('336699', ['lumMod', '50000']);
		const colors = new Map<string, DrawingColor>();
		expect(drawingPaint(unsupported, colors)).toBeUndefined();
		expect(drawingPaint(unsupported, colors)).toBeUndefined();
	});
});
