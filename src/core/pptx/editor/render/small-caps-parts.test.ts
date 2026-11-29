import { describe, expect, it } from 'vitest';

import {
	cellSmallCapsParts,
	lineThroughStyle,
	nestRunSmallCaps,
	smallCapsParts,
	smallCapsTextPieces,
	smallCapsTextWidth,
	strikeLayer,
	strikeoutMetrics,
	withoutLineThrough,
} from './small-caps-parts';
import type { PartTracker } from './small-caps-parts';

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

	it("draws the strike once at the run's size from the font's strikeout metrics", () => {
		// PowerPoint 16 PDF, 40 pt: the top of a 2.04 pt line 10.32 pt above the baseline in Arial,
		// 9.98 pt and 2.64 pt in Calibri, 14.33 pt and 2.04 pt in Aptos (0.12 pt grid).
		const px = (pt: number) => (pt * 4) / 3;
		expect(strikeoutMetrics('"Arial", "Liberation Sans", sans-serif')![0] * 40).toBeCloseTo(
			10.32,
			0,
		);
		expect(strikeoutMetrics('Calibri')![1] * 40).toBeCloseTo(2.64, 0);
		expect(strikeoutMetrics('Aptos')![0] * 40).toBeCloseTo(14.33, 1);
		expect(strikeoutMetrics('No Such Font')).toBeUndefined();
		const layer = strikeLayer({ fontFamily: 'Arial', fontSizePx: px(40) }, 50, false)!;
		expect(layer.backgroundImage).toBe('linear-gradient(currentColor, currentColor)');
		expect(Number.parseFloat(String(layer.backgroundSize).split(' ')[1]!)).toBeCloseTo(
			0.0498 * px(40),
			3,
		);
		expect(Number.parseFloat(String(layer.backgroundPosition).split(' ')[1]!)).toBeCloseTo(
			50 - 0.2588 * px(40),
			3,
		);
		expect(
			String(strikeLayer({ fontFamily: 'Arial', fontSizePx: 40 }, 50, true)!.backgroundSize).split(
				',',
			),
		).toHaveLength(2);
		expect(strikeLayer({ fontFamily: 'Unknown', fontSizePx: 40 }, 50, false)).toBeUndefined();
	});

	it('puts a run strike on the run when the renderer knows the ascent, not on the parts', () => {
		const tracker: PartTracker = { tracking: () => 0, pending: () => undefined, ascent: () => 45 };
		const run: { text: string; style: Record<string, string | number> } & {
			scriptRuns?: { text: string; style?: Record<string, string | number> }[];
		} = { text: 'Ab', style: { textDecoration: 'underline line-through' } };
		nestRunSmallCaps(run, { fontFamily: 'Arial', fontSizePx: 40 }, { textCaps: 'small' }, tracker);
		expect(run.style.textDecoration).toBe('underline');
		expect(run.style.backgroundImage).toBe('linear-gradient(currentColor, currentColor)');
		expect(run.scriptRuns!.map((part) => part.style?.textDecoration)).toStrictEqual([
			undefined,
			undefined,
		]);
	});

	it('kerns the pair across a part boundary at the size of its first letter', () => {
		// PowerPoint kerns "To" in small caps by the T-O pair at the T's size and "vA" by V-A at
		// the small V's size (COM BoundWidth, 40 pt Arial, kern="1200").
		const seen: [string, string, number | undefined][] = [];
		const tracker: PartTracker = {
			tracking: () => 0,
			pending: () => undefined,
			kerning: (left, right, font) => {
				seen.push([left, right, font.fontSizePx]);
				return -2;
			},
		};
		const pieces = smallCapsTextPieces('Tov', { fontSizePx: 40 }, 0, undefined, tracker, true);
		expect(seen).toStrictEqual([['T', 'O', 40]]);
		expect(pieces[0]!.style.marginRight).toBe('-2px');
		expect(pieces[1]!.style.marginRight).toBeUndefined();
		seen.length = 0;
		smallCapsTextPieces('vA', { fontSizePx: 40 }, 0, undefined, tracker, true);
		expect(seen).toStrictEqual([['V', 'A', 32]]);
		seen.length = 0;
		smallCapsTextPieces('To', { fontSizePx: 40 }, 0, undefined, tracker, false);
		expect(seen).toStrictEqual([]);
	});

	it('nests the word pieces of a u="words" run, keeping their underline', () => {
		const run: { text: string; style: Record<string, string | number> } & {
			underlineWordPieces?: { text: string; style?: Record<string, string | number> }[];
		} = {
			text: 'ab cd',
			style: {},
			underlineWordPieces: [
				{ text: 'ab', style: { textDecoration: 'underline' } },
				{ text: ' ' },
				{ text: 'cd', style: { textDecoration: 'underline' } },
			],
		};
		nestRunSmallCaps(run, { fontSizePx: 40 }, { textCaps: 'small' });
		expect(
			run.underlineWordPieces!.map((part) => [
				part.text,
				part.style?.textDecoration,
				part.style?.textTransform,
			]),
		).toStrictEqual([
			['ab', 'underline', 'uppercase'],
			[' ', undefined, undefined],
			['cd', 'underline', 'uppercase'],
		]);
	});
});
