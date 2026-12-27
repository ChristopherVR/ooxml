import { describe, expect, it } from 'vitest';
import type { VisioForeignVectorCommand } from '../foreign-vector';
import type { VisioStyle } from '../model';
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
const style = (lineWidth: number, lineDash?: number[]) =>
	({
		lineWidth,
		linePattern: lineDash ? 2 : 1,
		...(lineDash && { lineDash }),
	}) as unknown as VisioStyle;

describe('the pen of an ordinary line', () => {
	it('follows the zoom on the screen and leaves the saved width in the attribute', () => {
		expect(visioOutlinePen(style(0.005), canvas)).toEqual({
			attributes: { 'stroke-width': '0.005' },
			style: 'stroke-width: max(0.005, var(--vv-hairline, 0))',
		});
	});
	it('is that of the file in an export and at least a pixel wide in a picture', () => {
		const width = (points: number, context: typeof file) =>
			visioOutlinePen(style(points), context).attributes['stroke-width'];
		expect([width(0.005, file), width(0.005, picture), width(0.02, picture)]).toEqual([
			'0.005',
			'0.01',
			'0.02',
		]);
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
			'stroke-width: max(0, var(--vv-hairline, 0.0019)); stroke-dasharray: ' +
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

describe('the pen of a line in a metafile picture', () => {
	it('is widened in its own units in an even picture', () => {
		expect(visioForeignPen(upright, even, 1, canvas)).toEqual({
			attributes: { 'stroke-width': '1' },
			style: 'stroke-width: max(1, var(--vv-hairline, 0) / 0.002)',
		});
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
			style: 'stroke-width: max(20, var(--vv-hairline, 0) / 0.004)',
		});
	});
	it('is left alone in a picture without a height', () => {
		expect(visioForeignPen(upright, [1, 0, 0, 0, 0, 0], 3, canvas)).toEqual({
			attributes: { 'stroke-width': '3' },
			style: '',
		});
	});
});
