import type { PptxElement, TextSegment } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { buildParagraphs } from './text-paragraphs';
import { splitSmallCapsRun } from './text-run-small-caps';

const element = (segments: TextSegment[]): PptxElement =>
	({
		id: 'caps',
		type: 'text',
		x: 0,
		y: 0,
		width: 400,
		height: 100,
		textStyle: { fontSize: 20 },
		textSegments: segments,
	}) as unknown as PptxElement;

const runsOf = (style: TextSegment['style'], text: string) =>
	buildParagraphs(element([{ text, style }]))[0]!.runs.map((run) => ({
		text: run.text,
		fontSize: run.style.fontSize,
		textTransform: run.style.textTransform,
		fontVariantCaps: run.style.fontVariantCaps,
		smallCapsScale: run.smallCapsScale,
		charStart: run.charStart,
	}));

describe('small caps as PowerPoint draws them', () => {
	it('draws each lowercase piece as capitals at 0.8 of the run size, the rest at full size', () => {
		const runs = runsOf({ textCaps: 'small', fontSize: 20 }, 'Ab 1c');
		// The text stays the source text: the pieces are capitalised with CSS.
		expect(runs.map((run) => run.text).join('')).toBe('Ab 1c');
		expect(runs).toEqual([
			{ text: 'A', fontSize: '20px', charStart: 0 },
			{
				text: 'b',
				fontSize: '16px',
				textTransform: 'uppercase',
				smallCapsScale: 0.8,
				charStart: 1,
			},
			{ text: ' 1', fontSize: '20px', charStart: 2 },
			{
				text: 'c',
				fontSize: '16px',
				textTransform: 'uppercase',
				smallCapsScale: 0.8,
				charStart: 4,
			},
		]);
	});

	it('takes the size of a run that inherits the body size', () => {
		const runs = runsOf({ textCaps: 'small' }, 'xY');
		expect(runs[0]).toMatchObject({ text: 'x', fontSize: '16px', textTransform: 'uppercase' });
		expect(runs[1]).toMatchObject({ text: 'Y' });
		expect(runs[1]!.fontSize).toBeUndefined();
	});

	it('never uses the font small-cap glyphs', () => {
		for (const run of runsOf({ textCaps: 'small', fontSize: 20 }, 'Small Caps')) {
			expect(run.fontVariantCaps).toBeUndefined();
		}
	});

	it('leaves runs without small caps whole', () => {
		expect(runsOf({ fontSize: 20 }, 'ab')).toEqual([
			{ text: 'ab', fontSize: '20px', charStart: 0 },
		]);
	});

	it('capitalises in a superscript run without reducing the size', () => {
		const pieces = splitSmallCapsRun(
			'ab',
			{ fontSize: '13px', fontVariantCaps: 'small-caps' },
			{ fontSizePx: 13 },
			{ textCaps: 'small', baseline: 30000 },
		);
		expect(pieces).toHaveLength(1);
		expect(pieces[0]!.style).toMatchObject({ fontSize: '13px', textTransform: 'uppercase' });
		expect(pieces[0]!.smallCapsScale).toBe(1);
	});

	it('scales authored character spacing with a small piece', () => {
		// spc="500": 5 pt after a capital, 4 pt after a lowercase letter (PowerPoint COM).
		const pieces = splitSmallCapsRun(
			'Ab',
			{ fontSize: '20px' },
			{ fontSizePx: 20 },
			{ textCaps: 'small', characterSpacing: 500 },
		);
		expect(pieces[0]!.authoredPx).toBeCloseTo((5 * 4) / 3);
		expect(pieces[1]!.authoredPx).toBeCloseTo((4 * 4) / 3);
	});

	it('keeps a letter with no single capital (ß) uncapitalised, at the reduced size', () => {
		const pieces = splitSmallCapsRun('aß', {}, { fontSizePx: 20 }, { textCaps: 'small' });
		expect(
			pieces.map((piece) => [piece.text, piece.style.textTransform, piece.style.fontSize]),
		).toEqual([
			['a', 'uppercase', '16px'],
			['ß', undefined, '16px'],
		]);
	});
});
