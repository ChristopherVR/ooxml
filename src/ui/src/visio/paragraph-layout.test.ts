import { describe, it, expect } from 'vitest';
import { demoDocument } from 'ooxml-core/visio/ui';
import { layoutParagraphs } from './paragraph-layout';
import type { VisioParagraph } from 'ooxml-core/visio';
const paragraph: VisioParagraph = {
	start: 0,
	end: 11,
	horizontalAlign: 'left',
	indentLeft: 1,
	indentRight: 0,
	indentFirst: 1,
	spaceBefore: 0.5,
	spaceAfter: 0.3,
	lineSpacing: { kind: 'exact', value: 0.4 },
	direction: 'ltr',
};
describe('paragraph layout', () => {
	it.each(['ltr', 'rtl'] as const)(
		'aligns %s tabs to the expanded box with a negative left margin',
		(direction) => {
			const text = structuredClone(demoDocument.pages[0]!.shapes[0]!.text);
			text.plainText = 'm\tmm\tmmm';
			text.runs = [];
			text.width = 1;
			text.defaultTabStop = 0.5;
			text.margins = { left: -0.3, right: 0, top: 0, bottom: 0 };
			text.paragraphs = [
				{ ...paragraph, direction, end: text.plainText.length, indentLeft: 0, indentFirst: 0 },
			];
			const { lines } = layoutParagraphs(text, (s) => s.length * 0.05);
			expect(lines).toHaveLength(1);
			expect(lines[0]!.tabs!.origin).toBeCloseTo(0);
			expect(lines[0]!.width).toBeCloseTo(1.15);
		},
	);

	it('applies first-line indentation, paragraph spacing and exact line height', () => {
		const text = structuredClone(demoDocument.pages[0]!.shapes[0]!.text);
		text.plainText = 'hello world';
		text.width = 8;
		text.fontSize = 0.2;
		text.paragraphs = [paragraph];
		const result = layoutParagraphs(text, (s) => s.length);
		expect(result.lines).toHaveLength(2);
		expect(result.lines[0]!.x).toBe(2.06);
		expect(result.lines[1]!.x).toBe(1.06);
		expect(result.lines[0]!.height).toBe(0.4);
		expect(result.lines.map((line) => line.y)).toEqual([expect.closeTo(0.3), expect.closeTo(0.7)]);
		// The space before the first paragraph and after the last one is not used.
		expect(result.height).toBeCloseTo(0.8);
	});
	it('anchors lines without their hanging spaces, and starts a too wide one at its left edge', () => {
		const text = structuredClone(demoDocument.pages[0]!.shapes[0]!.text);
		text.plainText = 'ab  cd';
		text.runs = [];
		text.width = 3.5;
		text.margins = { left: 0, right: 0.5, top: 0, bottom: 0 };
		text.paragraphs = [
			{ ...paragraph, end: 6, indentLeft: 0, indentFirst: 0, horizontalAlign: 'center' },
		];
		const lines = () =>
			layoutParagraphs(text, (s) => s.length).lines.map((line) => [
				line.runs.map((run) => run.text).join(''),
				line.x,
				line.width,
			]);
		expect(lines()).toEqual([
			['ab', 1.5, 2],
			['cd', 1.5, 2],
		]);
		text.width = 1;
		expect(lines()[0]).toEqual(['a', 0.5, 1]);
	});
	it('finds the spaces that hang at the end of a line in linear time', () => {
		// A search for them that tries again from each space of a gap took a second in Node.
		const text = structuredClone(demoDocument.pages[0]!.shapes[0]!.text);
		text.plainText = `${' '.repeat(49_990)}x`;
		text.runs = [];
		text.width = 1e6;
		text.paragraphs = [{ ...paragraph, end: text.plainText.length, horizontalAlign: 'center' }];
		const start = performance.now();
		const [line] = layoutParagraphs(text, (s) => s.length).lines;
		expect(performance.now() - start).toBeLessThan(500);
		expect(line!.runs[0]!.text).toBe(text.plainText);
	});
	it('aligns right-to-left lines as Visio does, their hanging spaces included', () => {
		// Visio 16, Hebrew in a 72 pt box: a line of 63.2 pt with its space is at 8.86 to 72.07 for
		// HorzAlign 0, 4.46 for 1 and 0.05 to 63.27 for 2.
		const text = structuredClone(demoDocument.pages[0]!.shapes[0]!.text);
		text.runs = [];
		text.margins = { left: 0, right: 0, top: 0, bottom: 0 };
		const place = (plain: string, horizontalAlign: 'left' | 'center' | 'right', width = 9) => {
			text.plainText = plain;
			text.width = width;
			text.paragraphs = [
				{
					...paragraph,
					end: plain.length,
					indentLeft: 0,
					indentFirst: 0,
					direction: 'rtl',
					horizontalAlign,
				},
			];
			const [line] = layoutParagraphs(text, (s) => s.length).lines;
			return [line!.anchor, line!.x, line!.width];
		};
		const hebrew = '\u05d0\u05d1\u05d2 \u05d3\u05d4 \u05d5\u05d6\u05d7\u05d8';
		expect(place(hebrew, 'left')).toEqual(['start', 2, 7]);
		expect(place(hebrew, 'center')).toEqual(['start', 1, 7]);
		expect(place(hebrew, 'right')).toEqual(['start', 0, 7]);
		expect(place('aaa bb cccc', 'center')).toEqual(['start', 1, 7]);
		// A space with no room: the letters keep to the edge they start from.
		expect(place(hebrew, 'left', 6.5)).toEqual(['start', 0, 6.5]);
		expect(place(hebrew, 'right', 6.5)).toEqual(['start', 0, 6.5]);
		expect(place('aaa bb cccc', 'left', 6.5)).toEqual(['start', 0, 6.5]);
		// A letter wider than the box leaves it on the left.
		expect(place(hebrew, 'right', 0.5)).toEqual(['start', -0.5, 1]);
	});
	it('keeps a stretched right-to-left line in its box, and one without a space as it is', () => {
		const text = structuredClone(demoDocument.pages[0]!.shapes[0]!.text);
		text.runs = [];
		text.margins = { left: 0, right: 0, top: 0, bottom: 0 };
		text.width = 8;
		const place = (
			plain: string,
			horizontalAlign: 'justify' | 'distributed',
			direction: 'ltr' | 'rtl' = 'rtl',
		) => {
			text.plainText = plain;
			const range = { ...paragraph, end: plain.length, indentLeft: 0, indentFirst: 0 };
			text.paragraphs = [{ ...range, direction, horizontalAlign }];
			const [line] = layoutParagraphs(text, (s) => s.length).lines;
			return [line!.anchor, line!.x, line!.width, line!.span];
		};
		const hebrew = '\u05d0\u05d1 \u05d2\u05d3 \u05d4\u05d5\u05d6\u05d7';
		expect(place(hebrew, 'justify')).toEqual(['start', 0, 6, 8]);
		expect(place(hebrew, 'distributed')).toEqual(['start', 0, 6, 8]);
		expect(place('aa bb cccc', 'justify')).toEqual(['start', 0, 6, 8]);
		// Visio 16 aligns the first line of these to the side its paragraph starts from.
		expect(place('aaaaa bbbbb', 'justify')).toEqual(['start', 2, 6, 6]);
		expect(place('aaaaa bbbbb', 'justify', 'ltr')).toEqual(['start', 0, 5, 5]);
		expect(place('aaaaa bbbbb', 'distributed')).toEqual(['start', 0, 6, 8]);
	});
	it('preserves mixed run styles, direction and bullets in layout', () => {
		const text = structuredClone(demoDocument.pages[0]!.shapes[0]!.text);
		text.plainText = 'abc';
		text.width = 8;
		text.paragraphs = [
			{
				...paragraph,
				end: 3,
				direction: 'rtl',
				horizontalAlign: 'right',
				bullet: { text: '•', fontFamily: 'Arial', fontSize: 0.2, offset: 0.3 },
			},
		];
		const result = layoutParagraphs(text, (s) => s.length);
		expect(result.lines[0]!.direction).toBe('rtl');
		expect(result.lines[0]!.bullet?.text).toBe('•');
		expect(result.lines[0]!.align).toBe('right');
	});
});

import { vi } from 'vitest';
import { createTextLayoutBudget } from './text-layout';
describe('indexed and bounded paragraph layout', () => {
	it('indexes runs once rather than scanning every preceding run for each paragraph', () => {
		const text = structuredClone(demoDocument.pages[0]!.shapes[0]!.text);
		const count = 2500;
		let reads = 0;
		text.plainText = 'x\n'.repeat(count);
		text.width = 100;
		text.runs = Array.from({ length: count }, () => ({
			get text() {
				++reads;
				return 'x\n';
			},
			fontFamily: 'Arial',
			fontSize: 0.2,
			color: '#000',
			bold: false,
			italic: false,
			underline: false,
		}));
		text.paragraphs = Array.from({ length: count }, (_, i) => ({
			...paragraph,
			start: i * 2,
			end: i * 2 + 1,
			indentLeft: 0,
			indentFirst: 0,
		}));
		const budget = createTextLayoutBudget();
		const result = layoutParagraphs(text, (value) => value.length, budget);
		expect(result.lines).toHaveLength(count);
		expect(reads).toBeLessThan(count * 4);
		expect(budget.characters).toBe(count * 2);
		expect(budget.measurements).toBe(1);
	});
	it('measures a word of several Asian fonts as often as one in a single font', () => {
		const measurements = (count: number, shares: object, position?: 'superscript') => {
			const text = structuredClone(demoDocument.pages[0]!.shapes[0]!.text);
			// Words of 2,500 kanji with one to four kana after each, cut as Japanese is written.
			const word = (_: unknown, i: number) =>
				String.fromCharCode(0x4e00 + ((i * 7919) % 2500)) +
				String.fromCharCode(0x3042 + ((i * 31) % 80)).repeat(1 + (i % 4));
			text.plainText = Array.from({ length: count }, word).join('').slice(0, count);
			text.width = 3;
			delete text.paragraphs;
			const run = {
				text: text.plainText,
				fontFamily: 'Calibri',
				fontSize: 0.2,
				color: '#000',
				bold: false,
				italic: false,
				underline: false,
				...shares,
			};
			text.runs = [position ? { ...run, position } : run];
			const budget = createTextLayoutBudget();
			const { lines } = layoutParagraphs(text, (value) => value.length * 0.1, budget);
			expect(lines.length).toBeGreaterThan(400);
			return [budget.measurements, budget.fragments];
		};
		const shares = { ascent: 0.75, hanAscent: 0.762, kanaAscent: 0.859, hangulAscent: 0.8 };
		expect(measurements(15_000, shares)).toEqual(measurements(15_000, {}));
		expect(measurements(15_000, shares, 'superscript')).toEqual(
			measurements(15_000, {}, 'superscript'),
		);
		// The most measurements of one shape are 10,000: this many letters stay well within them.
		expect(measurements(30_000, shares)).toEqual(measurements(30_000, {}));
	});
	it('rejects overlapping, reversed or nonintegral ranges before measuring', () => {
		const text = structuredClone(demoDocument.pages[0]!.shapes[0]!.text);
		text.plainText = 'abcdef';
		const measure = vi.fn((value: string) => value.length);
		for (const ranges of [
			[
				{ start: 0, end: 4 },
				{ start: 3, end: 6 },
			],
			[
				{ start: 4, end: 6 },
				{ start: 0, end: 2 },
			],
			[{ start: 0.5, end: 3 }],
		]) {
			text.paragraphs = ranges.map((range) => ({ ...paragraph, ...range }));
			expect(() => layoutParagraphs(text, measure)).toThrow('ordered, non-overlapping');
		}
		expect(measure).not.toHaveBeenCalled();
	});
	it('counts paragraph separators and blank lines against shared budgets', () => {
		const text = structuredClone(demoDocument.pages[0]!.shapes[0]!.text);
		text.plainText = '\n\n\n';
		text.runs = [];
		text.paragraphs = [0, 1, 2].map((start) => ({ ...paragraph, start, end: start }));
		const budget = createTextLayoutBudget({ maxLines: 2 });
		expect(() => layoutParagraphs(text, (value) => value.length, budget)).toThrow('line budget');
		expect(budget.characters).toBe(3);
		expect(budget.lines).toBe(2);
	});
	it('applies one per-shape measurement limit across all its paragraphs', () => {
		const text = structuredClone(demoDocument.pages[0]!.shapes[0]!.text);
		text.plainText = 'a\nb\nc';
		text.runs = [];
		text.paragraphs = [0, 2, 4].map((start) => ({ ...paragraph, start, end: start + 1 }));
		const measure = vi.fn((value: string) => value.length);
		expect(() =>
			layoutParagraphs(text, measure, createTextLayoutBudget({ maxShapeMeasurements: 2 })),
		).toThrow('measurement budget');
		expect(measure).toHaveBeenCalledTimes(2);
	});
	it('preserves offsets across run boundaries and empty runs', () => {
		const text = structuredClone(demoDocument.pages[0]!.shapes[0]!.text);
		text.plainText = 'abcd';
		text.width = 100;
		text.runs = ['', 'ab', '', 'cd', ''].map((value) => ({
			text: value,
			fontFamily: 'Arial',
			fontSize: 0.2,
			color: '#000',
			bold: false,
			italic: false,
			underline: false,
		}));
		text.paragraphs = [{ ...paragraph, start: 1, end: 3 }];
		const result = layoutParagraphs(text, (value) => value.length);
		expect(result.lines[0]!.runs.map((run) => run.text).join('')).toBe('bc');
	});
});
