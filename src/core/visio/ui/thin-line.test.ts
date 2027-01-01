import { describe, expect, it } from 'vitest';
import type { VisioForeignVectorCommand } from '../foreign-vector';
import type { VisioStyle } from '../model';
import { cssNumbers } from '../../test-support/css-calc';
import { visioForeignPen, visioOutlinePen } from './thin-line';

const path = (text: string): VisioForeignVectorCommand[] =>
	[...text.matchAll(/([MLC])([^MLC]*)/g)].map(([, command, values]) => ({
		command: command as 'M' | 'L' | 'C',
		values: values!.trim().split(' ').map(Number),
	}));
const upright = path('M5 1 L5 9');
const bend = path('M0 0 L4 0 L4 4');
const [even, uneven] = [
	[0.002, 0, 0, 0.002, 0, 0],
	[0.004, 0, 0, 0.001, 0, 0],
] as const;
const canvas = { static: false, zoomed: true };
const page = { static: false };
const file = { static: true };
const picture = { static: true, hairline: 0.01 };
const widthOf = (css: string, variables: Record<string, number>) =>
	cssNumbers(/stroke-width: ([^;]+)/.exec(css)![1]!, variables)[0]!;
const style = (lineWidth: number, lineDash?: number[]) =>
	({
		lineWidth,
		linePattern: lineDash ? 2 : 1,
		...(lineDash && { lineDash }),
	}) as unknown as VisioStyle;

describe('the pen of an ordinary line', () => {
	it('follows the zoom on the screen and leaves the saved width in the attribute', () => {
		const pen = visioOutlinePen(style(0.005), canvas);
		expect(pen.attributes).toEqual({ 'stroke-width': '0.005' });
		// A line of less than one and a half pixels is one pixel wide.
		const shown = (hairline: number) => widthOf(pen.style, { '--vv-hairline': hairline });
		expect([0.01, 0.0034, 0.0033, 0.001].map(shown)).toEqual([0.01, 0.0034, 0.005, 0.005]);
		expect(widthOf(pen.style, {})).toBe(0.005);
	});
	it('is that of the file in an export and at least a pixel wide in a picture', () => {
		const width = (points: number, context: typeof file) =>
			visioOutlinePen(style(points), context).attributes['stroke-width'];
		expect([
			width(0.005, file),
			width(0.005, picture),
			width(0.0149, picture),
			width(0.02, picture),
		]).toEqual(['0.005', '0.01', '0.01', '0.02']);
	});
	it('counts the dashes of a line without a width from the width it is drawn at', () => {
		expect(visioOutlinePen(style(0, [7, 5]), picture).attributes).toEqual({
			'stroke-width': '0.01',
			'stroke-dasharray': '0.07 0.05',
		});
		const [dash, gap] = visioOutlinePen(style(0, [7, 5]), file)
			.attributes['stroke-dasharray']!.split(' ')
			.map(Number);
		expect([dash! * 96, gap! * 96]).toEqual([expect.closeTo(7), expect.closeTo(5)]);
		expect(visioOutlinePen(style(0, [7, 5]), canvas).style).toBe(
			'stroke-width: var(--vv-hairline, 0.0019); stroke-dasharray: ' +
				'calc(7px * var(--vv-hairline, 0.0019)) calc(5px * var(--vv-hairline, 0.0019))',
		);
		const dots = { ...style(0, [0, 5]), lineDashDotLength: 0.0001 };
		expect(visioOutlinePen(dots, canvas).style).toMatch(/dasharray: 0.0001px calc\(5px/);
	});
	it('leaves another dashed line as thin as it is, as Visio does', () => {
		for (const context of [canvas, picture, file])
			expect(visioOutlinePen(style(0.005, [7, 5]), context)).toEqual({
				attributes: { 'stroke-width': '0.005', 'stroke-dasharray': '0.035 0.025' },
				style: '',
			});
	});
});

describe('the pen of a line too thin for its dashes', () => {
	it('is a pixel wide with flat ends, and keeps the saved width in a file', () => {
		const fine = style(0.001, [2, 1]);
		expect(visioOutlinePen(fine, picture).attributes).toMatchObject({
			'stroke-width': '0.01',
			'stroke-linecap': 'butt',
		});
		expect(visioOutlinePen(fine, file).attributes).toEqual({
			'stroke-width': '0.001',
			'stroke-dasharray': '0.002 0.001',
		});
		expect(widthOf(visioOutlinePen(fine, canvas).style, { '--vv-hairline': 0.01 })).toBe(0.01);
	});
});

describe('the pen of a line in a metafile picture', () => {
	it('keeps a zero-width stroke one device pixel wide at high density and in raster output', () => {
		const screen = visioForeignPen(bend, uneven, 1, canvas, true);
		expect(screen.attributes['vector-effect']).toBe('non-scaling-stroke');
		expect(widthOf(screen.style, { '--vv-pixel': 0.5 })).toBe(0.5);
		const raster = { static: true, hairline: 0.001 };
		expect(visioForeignPen(upright, even, 1, raster, true).attributes).toEqual({
			'stroke-width': '0.5',
		});
		expect(visioForeignPen(bend, uneven, 1, raster, true).attributes).toEqual({
			'stroke-width': '1',
			'vector-effect': 'non-scaling-stroke',
		});
		expect(visioForeignPen(bend, uneven, 1, file, true)).toEqual({
			attributes: { 'stroke-width': '1' },
			style: '',
		});
	});
	it('is widened in its own units in an even picture', () => {
		expect(visioForeignPen(upright, even, 1, canvas)).toEqual({
			attributes: { 'stroke-width': '1' },
			style: expect.any(String),
		});
		const { style: css } = visioForeignPen(upright, even, 1, canvas);
		// A unit is 0.002 inches: half a pixel of 0.004, more than one and a half of 0.001.
		expect(widthOf(css, { '--vv-hairline': 0.004 })).toBeCloseTo(2);
		expect(widthOf(css, { '--vv-hairline': 0.001 })).toBe(1);
		expect(visioForeignPen(upright, even, 1, file)).toEqual({
			attributes: { 'stroke-width': '1' },
			style: '',
		});
		expect(visioForeignPen(upright, even, 1, picture).attributes).toEqual({ 'stroke-width': '5' });
		expect(visioForeignPen(upright, even, 9, picture).attributes).toEqual({ 'stroke-width': '9' });
	});
	it('is measured in shown pixels in an uneven one, but for thick bends', () => {
		const shown = (commands: typeof bend, width: number, context: typeof canvas | typeof picture) =>
			visioForeignPen(commands, uneven, width, context);
		for (const pen of [shown(upright, 1, canvas), shown(bend, 1, canvas)])
			expect(pen.attributes).toEqual({
				'stroke-width': '1',
				'vector-effect': 'non-scaling-stroke',
			});
		expect(shown(upright, 20, picture).attributes).toEqual({
			'stroke-width': '8',
			'vector-effect': 'non-scaling-stroke',
		});
		expect(shown(bend, 1, picture).attributes['stroke-width']).toBe('1');
		for (const context of [canvas, picture])
			expect(shown(bend, 20, context).attributes).toEqual({ 'stroke-width': '20' });
	});
	it('keeps its own width where nobody says how large a pixel is', () => {
		expect(visioForeignPen(upright, uneven, 20, page)).toEqual({
			attributes: { 'stroke-width': '20' },
			style: expect.any(String),
		});
		expect(widthOf(visioForeignPen(upright, uneven, 20, page).style, {})).toBe(20);
	});
	it('is left alone in a picture without a height', () => {
		expect(visioForeignPen(upright, [1, 0, 0, 0, 0, 0], 3, canvas)).toEqual({
			attributes: { 'stroke-width': '3' },
			style: '',
		});
	});
});
