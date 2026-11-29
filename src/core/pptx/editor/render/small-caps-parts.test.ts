import { describe, expect, it } from 'vitest';

import {
	cellSmallCapsParts,
	lineThroughStyle,
	nestRunSmallCaps,
	smallCapsParts,
	smallCapsTextWidth,
	withoutLineThrough,
} from './small-caps-parts';

describe('small caps parts', () => {
	it('draws lowercase parts as capitals at 0.8 em, the rest as they are', () => {
		expect(smallCapsParts('Ab 1c')).toStrictEqual([
			{ text: 'A', caps: false, style: {} },
			{
				text: 'b',
				scale: 0.8,
				caps: true,
				style: { fontSize: '0.8em', textTransform: 'uppercase' },
			},
			{ text: ' 1', caps: false, style: {} },
			{
				text: 'c',
				scale: 0.8,
				caps: true,
				style: { fontSize: '0.8em', textTransform: 'uppercase' },
			},
		]);
	});

	it('keeps ß itself and does not reduce a superscript', () => {
		expect(smallCapsParts('ß')[0]).toStrictEqual({
			text: 'ß',
			scale: 0.8,
			caps: false,
			style: { fontSize: '0.8em' },
		});
		expect(smallCapsParts('a', 30000)[0]!.style.fontSize).toBe('1em');
	});

	it('moves a line-through off the run, keeping its underline', () => {
		expect(lineThroughStyle({ textDecoration: 'underline line-through' })).toStrictEqual({
			textDecoration: 'line-through',
		});
		expect(
			lineThroughStyle({ textDecoration: 'line-through', textDecorationStyle: 'double' }),
		).toStrictEqual({ textDecoration: 'line-through', textDecorationStyle: 'double' });
		expect(lineThroughStyle({ textDecoration: 'underline' })).toBeUndefined();
		expect(
			withoutLineThrough({ textDecoration: 'underline line-through', color: 'red' }),
		).toStrictEqual({ textDecoration: 'underline', color: 'red' });
		expect(
			withoutLineThrough({ textDecoration: 'line-through', textDecorationStyle: 'double' }),
		).toStrictEqual({});
	});

	it('nests a run in parts with their spacing and the strike on each part', () => {
		const run: { text: string; style: Record<string, string | number> } & {
			scriptRuns?: { text: string; style?: Record<string, string | number> }[];
		} = {
			text: 'Ab',
			style: { fontSize: '20px', textDecoration: 'line-through', fontVariantCaps: 'small-caps' },
		};
		expect(
			nestRunSmallCaps(run, { fontSizePx: 20 }, { textCaps: 'small', characterSpacing: 300 }),
		).toBe(true);
		expect(run.style).toStrictEqual({ fontSize: '20px' });
		expect(run.scriptRuns).toStrictEqual([
			{ text: 'A', style: { textDecoration: 'line-through', letterSpacing: '4px' } },
			{
				text: 'b',
				style: {
					textDecoration: 'line-through',
					fontSize: '0.8em',
					textTransform: 'uppercase',
					letterSpacing: '3.2px',
				},
			},
		]);
		expect(nestRunSmallCaps({ text: 'x', style: {} }, {}, { textCaps: 'all' })).toBe(false);
	});

	it('gives a cell its authored spacing only', () => {
		expect(cellSmallCapsParts('a', undefined, undefined, true)).toStrictEqual([
			{
				text: 'a',
				style: {
					textDecoration: 'line-through',
					fontSize: '0.8em',
					textTransform: 'uppercase',
					letterSpacing: 'normal',
				},
			},
		]);
	});

	it('measures small caps as drawn: capitals at 0.8 of the size', () => {
		const measure = (text: string) => (text === text.toUpperCase() ? 10 : 7) * text.length;
		expect(smallCapsTextWidth('Ab', {}, undefined, measure, (_, __, width) => width)).toBeCloseTo(
			10 + 8,
		);
	});
});
