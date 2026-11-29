import type { PptxElement, TextSegment } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { cellRunContent } from './table-cell-caps';
import { cellRunStyle } from './table-style';
import { buildParagraphs } from './text-paragraphs';
import { nestSmallCaps, smallCapsTextPieces, withoutLineThrough } from './text-run-small-caps';
import { buildTabContext } from './text-tab-layout';
import { buildRunTabLines } from './text-tab-run-build';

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

const runsOf = (style: TextSegment['style'], text: string, extra: Partial<TextSegment> = {}) =>
	buildParagraphs(element([{ text, style, ...extra }]))[0]!.runs;

/** What a run draws: its text, or its nested parts with their size and case. */
const drawn = (runs: ReturnType<typeof runsOf>) =>
	runs.map((run) => ({
		text: run.text,
		fontSize: run.style.fontSize,
		parts: run.scriptRuns?.map((part) => [
			part.text,
			part.style?.fontSize,
			part.style?.textTransform,
		]),
		charStart: run.charStart,
	}));

describe('small caps as PowerPoint draws them', () => {
	it('nests the run as parts, each lowercase part as capitals at 0.8, in a full-size run', () => {
		const runs = runsOf({ textCaps: 'small', fontSize: 20 }, 'Ab 1c');
		// The text stays the source text: the parts are capitalised with CSS.
		expect(runs.map((run) => run.text).join('')).toBe('Ab 1c');
		expect(drawn(runs)).toEqual([
			{
				text: 'Ab 1c',
				fontSize: '20px',
				parts: [
					['A', undefined, undefined],
					['b', '0.8em', 'uppercase'],
					[' 1', undefined, undefined],
					['c', '0.8em', 'uppercase'],
				],
				charStart: 0,
			},
		]);
	});

	it('takes the size of a run that inherits the body size', () => {
		expect(drawn(runsOf({ textCaps: 'small' }, 'xY'))[0]!.parts).toEqual([
			['x', '0.8em', 'uppercase'],
			['Y', undefined, undefined],
		]);
	});

	it('never uses the font small-cap glyphs', () => {
		for (const run of runsOf({ textCaps: 'small', fontSize: 20 }, 'Small Caps')) {
			expect(run.style.fontVariantCaps).toBeUndefined();
		}
	});

	it('leaves runs without small caps whole', () => {
		expect(drawn(runsOf({ fontSize: 20 }, 'ab'))).toEqual([
			{ text: 'ab', fontSize: '20px', parts: undefined, charStart: 0 },
		]);
	});

	it('keeps the underline on the full-size run and moves a strike onto the parts', () => {
		const [run] = runsOf({ textCaps: 'small', fontSize: 20, underline: true }, 'Ab');
		// The run draws the underline once at full size, through its smaller part.
		expect(run!.style.textDecoration).toBe('underline');
		expect(run!.scriptRuns!.map((part) => part.style?.textDecoration)).toEqual([
			undefined,
			undefined,
		]);
		const [struck] = runsOf(
			{ textCaps: 'small', fontSize: 20, underline: true, strikethrough: true },
			'Ab',
		);
		expect(struck!.style.textDecoration).toBe('underline');
		expect(struck!.scriptRuns!.map((part) => part.style?.textDecoration)).toEqual([
			'line-through',
			'line-through',
		]);
	});

	it('capitalises in a superscript run without reducing the size', () => {
		const parts = nestSmallCaps([{ text: 'ab' }], { fontSizePx: 13 }, 0, 30000, undefined);
		expect(parts[0]!.style).toMatchObject({ fontSize: '1em', textTransform: 'uppercase' });
	});

	it('scales authored character spacing with a small part', () => {
		// spc="500": 5 pt after a capital, 4 pt after a lowercase letter (PowerPoint COM).
		const parts = smallCapsTextPieces('Ab', { fontSizePx: 20 }, (5 * 4) / 3, undefined, false);
		expect(Number.parseFloat(String(parts[0]!.style.letterSpacing))).toBeCloseTo((5 * 4) / 3);
		expect(Number.parseFloat(String(parts[1]!.style.letterSpacing))).toBeCloseTo((4 * 4) / 3);
	});

	it('keeps a letter with no single capital (ß) uncapitalised, at the reduced size', () => {
		const parts = nestSmallCaps([{ text: 'aß' }], { fontSizePx: 20 }, 0, undefined, undefined);
		expect(
			parts.map((part) => [part.text, part.style?.textTransform, part.style?.fontSize]),
		).toEqual([
			['a', 'uppercase', '0.8em'],
			['ß', undefined, '0.8em'],
		]);
	});

	it('nests a ruby base run in small caps, keeping it one run', () => {
		const [run] = runsOf({ textCaps: 'small', fontSize: 20 }, 'Ab', { rubyText: 'x' });
		expect(run!.ruby).toBeDefined();
		expect(run!.text).toBe('Ab');
		expect(run!.style.fontVariantCaps).toBeUndefined();
		expect(run!.scriptRuns!.map((part) => [part.text, part.style?.fontSize])).toEqual([
			['A', undefined],
			['b', '0.8em'],
		]);
	});

	it('nests a u="words" ruby run in parts like any ruby run', () => {
		// The renderer underlines `u="words"` like PowerPoint, continuously (`splitsUnderlineIntoWords`),
		// so the run has no word pieces and nests its text.
		const [run] = runsOf(
			{ textCaps: 'small', fontSize: 20, underline: true, underlineStyle: 'words' },
			'ab cd',
			{ rubyText: 'x' },
		);
		expect(run!.style.fontVariantCaps).toBeUndefined();
		expect(run!.scriptRuns!.map((part) => [part.text, part.style?.textTransform])).toEqual([
			['ab', 'uppercase'],
			[' ', undefined],
			['cd', 'uppercase'],
		]);
	});

	it('nests each tab piece in small caps and lays it out at its drawn width', () => {
		const stops = [{ position: 200, align: 'r' as const }];
		const caps = buildTabContext(stops, 96, 20, 'Arial', false, false, {
			smallCaps: { baseline: undefined },
		})!;
		const plain = buildTabContext(stops, 96, 20, 'Arial', false, false)!;
		const width = (text: string) => text.length * 10;
		const [line] = buildRunTabLines('Ab\tcd', caps, { textDecoration: 'line-through' }, width);
		const [first, second] = line!.pieces;
		expect(first!.caps!.map((part) => [part.text, part.style?.fontSize])).toEqual([
			['A', undefined],
			['b', '0.8em'],
		]);
		expect(second!.style.textDecoration).toBeUndefined();
		expect(second!.caps![0]!.style?.textDecoration).toBe('line-through');
		// A right stop at 200 px: "Ab" is 10 + 8 px and "CD" 16 px wide as drawn, not 20 and 20.
		expect(second!.leaderStyle!.width).toBe('166px');
		const [plainLine] = buildRunTabLines('Ab\tcd', plain, undefined, width);
		expect(plainLine!.pieces[1]!.leaderStyle!.width).toBe('160px');
	});
});

describe('small caps in table cells', () => {
	it('draws All caps in capitals', () => {
		expect(cellRunStyle({ text: 'ab', textCaps: 'all' }).textTransform).toBe('uppercase');
	});

	it('nests Small caps parts inside the run, its strike on the parts', () => {
		const run = { text: 'Ab', textCaps: 'small' as const, fontSize: 15, strikethrough: true };
		expect(cellRunStyle(run).textDecoration).toBeUndefined();
		expect(
			cellRunContent(run)!.map((part) => [
				part.text,
				part.style?.fontSize,
				part.style?.textTransform,
				part.style?.textDecoration,
			]),
		).toEqual([
			['A', undefined, undefined, 'line-through'],
			['b', '0.8em', 'uppercase', 'line-through'],
		]);
		expect(cellRunContent({ text: 'ab' })).toBeUndefined();
	});

	it('keeps a run underline whole', () => {
		expect(withoutLineThrough({ textDecoration: 'underline line-through' })).toEqual({
			textDecoration: 'underline',
		});
	});
});
