import { signedTwips, twips } from '../index';
import { describe, expect, it } from 'vitest';
import { layoutParagraph } from './paragraph-layout';
import type { LayoutParagraph, LayoutRun } from './input';
import type { TextMeasurer } from './measure';
import { at } from './test-helpers';
import { tokenPosition } from './text-breaks';

// A measurer with clean, font-agnostic numbers: 10px per character, 20px lines.
const measurer: TextMeasurer = {
	widthOf: (text) => text.length * 10,
	lineHeightOf: () => 20,
};
const noop = () => {};
const lineText = (fragments: { text: string }[]) => fragments.map((f) => f.text).join('');
function paragraph(runs: LayoutRun[], overrides: Partial<LayoutParagraph> = {}): LayoutParagraph {
	return { kind: 'paragraph', id: 'p1', runs, ...overrides };
}

describe('layoutParagraph line breaking', () => {
	it.each([
		['page', 'page'],
		['column', 'column'],
	] as const)(
		'indents the text after a %s break that opens the paragraph as its first line',
		(_, breakAfter) => {
			const input = paragraph([{ text: '', breakAfter, sourceLength: 1 }, { text: 'aa bb cc' }], {
				indentLeftTwips: signedTwips(1500),
				hangingTwips: twips(750),
			});
			// Word 16: the hanging indent goes to the first line of text, after the break's own line.
			const lines = layoutParagraph(input, 300, measurer, noop).lines;
			expect(lines.map((line) => [lineText(line.fragments), line.fragments[0]?.xPx])).toEqual([
				['', undefined],
				['aa bb cc', 50],
			]);
		},
	);

	it('keeps the left indent after a line break', () => {
		const input = paragraph([{ text: 'aa\nbb' }], {
			indentLeftTwips: signedTwips(1500),
			hangingTwips: twips(750),
		});
		const lines = layoutParagraph(input, 300, measurer, noop).lines;
		expect(lines.map((line) => line.fragments[0]?.xPx)).toEqual([50, 100]);
	});

	it('clears a top-and-bottom float when the grid expands the line into its wrapping area', () => {
		const result = layoutParagraph(
			paragraph([{ text: 'text' }], { gridLinePitchPx: 30 }),
			90,
			measurer,
			noop,
			(top, height) => ({
				leftInsetPx: 0,
				rightInsetPx: 0,
				gapBeforePx: top < 45 && top + height > 25 ? 45 - top : 0,
			}),
		);
		expect(at(result.lines, 0).yPx).toBe(45);
	});

	it('breaks oversized words at complete graphemes and resumes from inside a word', () => {
		const grapheme = 'e\u0301';
		const text = grapheme.repeat(150);
		const input = paragraph([{ text }]);
		const result = layoutParagraph(input, 55, measurer, noop);
		expect(result.lines).toHaveLength(75);
		for (const [index, line] of result.lines.entries()) {
			expect(lineText(line.fragments)).toBe(grapheme.repeat(2));
			expect(line).toMatchObject({ sourceStart: index * 4, sourceEnd: index * 4 + 4 });
			expect(at(line.fragments, 0).widthPx).toBe(40);
		}
		const continued = layoutParagraph(
			input,
			65,
			measurer,
			noop,
			undefined,
			tokenPosition(at(result.lines, 0).nextToken!, at(result.lines, 0).nextTokenOffset),
		);
		expect(at(continued.lines, 0)).toMatchObject({ sourceStart: 4, sourceEnd: 10 });
		expect(continued.lines.map((line) => lineText(line.fragments)).join('')).toBe(text.slice(4));
	});

	it('wraps at word boundaries to fit the available width', () => {
		const result = layoutParagraph(paragraph([{ text: 'aaaa bbbb cccc' }]), 90, measurer, noop);
		expect(result.lines).toHaveLength(2);
		expect(lineText(at(result.lines, 0).fragments)).toBe('aaaa bbbb');
		expect(lineText(at(result.lines, 1).fragments)).toBe('cccc');
	});

	it('keeps full-width spaces in a blank paragraph on one line', () => {
		const space = '\u3000';
		const runs = [{ text: space.repeat(2) }, { text: space.repeat(6) }];
		const result = layoutParagraph(paragraph(runs), 70, measurer, noop);
		expect(result.lines.map((line) => lineText(line.fragments))).toEqual([space.repeat(8)]);
		expect(at(result.lines, 0).sourceEnd).toBe(8);
	});

	it.each([
		['left', 0],
		['center', 20],
		['right', 40],
	] as const)('aligns %s before the full-width spaces that hang at a wrap', (align, xPx) => {
		const space = '\u3000'.repeat(6);
		const runs = [{ text: '甲乙丙' }, { text: space }, { text: '丁戊己' }];
		const result = layoutParagraph(paragraph(runs, { align }), 70, measurer, noop);
		expect(result.lines.map((line) => lineText(line.fragments))).toEqual([
			'甲乙丙' + space,
			'丁戊己',
		]);
		const first = at(result.lines, 0);
		expect(at(first.fragments, 0).xPx).toBe(xPx);
		expect(first.fragments.at(-1)).toMatchObject({ text: '\u3000', xPx: xPx + 80, widthPx: 10 });
		expect(first.sourceEnd).toBe(9);
	});

	it('honors manual line breaks without wrapping the rest of the width', () => {
		const result = layoutParagraph(paragraph([{ text: 'one\ntwo' }]), 200, measurer, noop);
		expect(result.lines).toHaveLength(2);
		expect(lineText(at(result.lines, 0).fragments)).toBe('one');
		expect(lineText(at(result.lines, 1).fragments)).toBe('two');
	});

	it('reports an explicit page break as a line boundary', () => {
		const result = layoutParagraph(
			paragraph([{ text: 'first', breakAfter: 'page' }, { text: 'second' }]),
			200,
			measurer,
			noop,
		);
		expect(result.lines).toHaveLength(2);
		expect(result.pageBreakAfterLine.has(0)).toBe(true);
		expect(result.columnBreakAfterLine.size).toBe(0);
		expect(lineText(at(result.lines, 0).fragments)).toBe('first');
		expect(lineText(at(result.lines, 1).fragments)).toBe('second');
	});

	it('advances tabs to the next default half-inch stop', () => {
		const result = layoutParagraph(paragraph([{ text: 'A\tB' }]), 200, measurer, noop);
		const [a, tab, b] = at(result.lines, 0).fragments;
		expect(a).toMatchObject({ text: 'A', xPx: 0, widthPx: 10 });
		expect(tab).toMatchObject({ text: '', xPx: 10, widthPx: 38 }); // 48px stop - 10px used
		expect(b).toMatchObject({ text: 'B', xPx: 48, widthPx: 10 });
	});
});

describe('layoutParagraph alignment', () => {
	it('keeps natural spaces at soft breaks, including consecutive and terminal breaks', () => {
		const result = layoutParagraph(
			paragraph([{ text: 'aa bb\n\ncc dd ee ff\n' }], {
				align: 'justify',
				doNotExpandShiftReturn: true,
			}),
			60,
			measurer,
			noop,
		);
		expect(result.lines.map((line) => lineText(line.fragments))).toEqual([
			'aa bb',
			'',
			'cc dd',
			'ee ff',
			// The paragraph mark after a terminal break takes an empty line of its own (#429).
			'',
		]);
		expect(result.lines.at(-1)?.trailingBreakMark).toMatchObject({ xPx: 0 });
		expect(
			result.lines.flatMap((line) =>
				line.fragments.filter((f) => f.text === ' ').map((f) => f.widthPx),
			),
		).toEqual([10, 20, 10]);
	});

	it.each([
		['page', true],
		['page', false],
		['column', true],
		['column', false],
	] as const)(
		'keeps a line ending in a %s break at its natural width (doNotExpandShiftReturn: %s)',
		(breakAfter, doNotExpandShiftReturn) => {
			const result = layoutParagraph(
				paragraph([{ text: 'aa bb', breakAfter }, { text: 'cc dd ee ff' }], {
					align: 'justify',
					...(doNotExpandShiftReturn ? { doNotExpandShiftReturn } : {}),
				}),
				60,
				measurer,
				noop,
			);
			expect(at(at(result.lines, 0).fragments, 1)).toMatchObject({ text: ' ', widthPx: 10 });
			// A wrapped line after the break is still justified.
			expect(at(at(result.lines, 1).fragments, 1)).toMatchObject({ text: ' ', widthPx: 20 });
		},
	);

	it('can still tighten a line that slightly overflows before a soft break', () => {
		const result = layoutParagraph(
			paragraph([{ text: 'aaaa bbbb\ncc' }], { align: 'justify', doNotExpandShiftReturn: true }),
			89,
			measurer,
			noop,
		);
		expect(result.lines.map((line) => lineText(line.fragments))).toEqual(['aaaa bbbb', 'cc']);
		expect(at(at(result.lines, 0).fragments, 1)).toMatchObject({ text: ' ', widthPx: 9 });
	});

	it('distributes extra space on justified lines but not the paragraph’s last line', () => {
		const result = layoutParagraph(
			paragraph([{ text: 'aa bb cc dd' }], { align: 'justify' }),
			60,
			measurer,
			noop,
		);
		expect(result.lines).toHaveLength(2);
		const spaceFragments = at(result.lines, 0).fragments.filter((f) => f.text === ' ');
		expect(spaceFragments.every((f) => f.widthPx > 10)).toBe(true);
		const lastLineSpaces = at(result.lines, 1).fragments.filter((f) => f.text === ' ');
		expect(lastLineSpaces.every((f) => f.widthPx === 10)).toBe(true);
	});

	it('applies firstLineTwips only to the paragraph’s first line', () => {
		const result = layoutParagraph(
			paragraph([{ text: 'AB\nCD' }], { align: 'right', firstLineTwips: twips(150) }),
			100,
			measurer,
			noop,
		);
		// The first line's box starts 10px in and still ends at the right edge: 10 + (90 - 20).
		expect(at(at(result.lines, 0).fragments, 0).xPx).toBe(80);
		expect(at(at(result.lines, 1).fragments, 0).xPx).toBe(80); // 100 - 20
	});

	it('applies hangingTwips as a first-line outdent', () => {
		const result = layoutParagraph(
			paragraph([{ text: 'AB\nCD' }], { align: 'right', hangingTwips: twips(150) }),
			100,
			measurer,
			noop,
		);
		// The first line's box starts 10px out (-10) and still ends at the right edge: -10 + (110 - 20).
		expect(at(at(result.lines, 0).fragments, 0).xPx).toBe(80);
		expect(at(at(result.lines, 1).fragments, 0).xPx).toBe(80); // 100 - 20
	});

	it('offsets left-aligned lines by the left indent and first-line indent', () => {
		const result = layoutParagraph(
			paragraph([{ text: 'AB\nCD' }], {
				indentLeftTwips: signedTwips(300),
				firstLineTwips: twips(150),
			}),
			100,
			measurer,
			noop,
		);
		expect(at(at(result.lines, 0).fragments, 0).xPx).toBe(30); // 20 + 10
		expect(at(at(result.lines, 1).fragments, 0).xPx).toBe(20);
	});

	it.each([
		[{ firstLineTwips: twips(150) }, 60],
		[{ hangingTwips: twips(150) }, 80],
	] as const)(
		'applies the first-line indent at the right edge of right-to-left text',
		(lead, x) => {
			const result = layoutParagraph(
				paragraph([{ text: 'AB\nCD' }], {
					direction: 'rtl',
					indentLeftTwips: signedTwips(300),
					indentRightTwips: signedTwips(450),
					indentStartTwips: signedTwips(150),
					...lead,
				}),
				100,
				measurer,
				noop,
			);
			expect(result.lines.map((line) => at(line.fragments, 0).xPx)).toEqual([x, 70]);
		},
	);
});

describe('justified right-to-left text', () => {
	const drawn = (text: string, overrides: Partial<LayoutParagraph> = {}) =>
		layoutParagraph(
			paragraph([{ text }], { direction: 'rtl', align: 'justify', ...overrides }),
			100,
			measurer,
			noop,
		).lines.map((line) => ({
			words: line.fragments
				.filter((part) => part.text.trim())
				.map((part) => [part.text, Math.round(part.xPx)]),
			rightEdge: line.rightAlignEdgePx,
			indent: line.textIndentPx,
		}));

	it('fills the width of a full line and starts the last line at the right', () => {
		expect(drawn('\u05d0\u05d0\u05d0 \u05d1\u05d1\u05d1 \u05d2\u05d2\u05d2 \u05d3\u05d3')).toEqual([
			{
				words: [
					['\u05d1\u05d1\u05d1', 0],
					['\u05d0\u05d0\u05d0', 70],
				],
				rightEdge: undefined,
				indent: undefined,
			},
			{
				words: [
					['\u05d3\u05d3', 40],
					['\u05d2\u05d2\u05d2', 70],
				],
				rightEdge: 100,
				indent: undefined,
			},
		]);
	});

	it('starts a line of one word, which has no space to stretch, at the right', () => {
		const lines = drawn(
			'\u05d0\u05d0\u05d0\u05d0\u05d0\u05d0 \u05d1\u05d1\u05d1\u05d1\u05d1\u05d1\u05d1',
		);
		expect(lines.map(({ words }) => words)).toEqual([
			[['\u05d0\u05d0\u05d0\u05d0\u05d0\u05d0', 40]],
			[['\u05d1\u05d1\u05d1\u05d1\u05d1\u05d1\u05d1', 30]],
		]);
	});

	it('ends the last line at the indent of the right side', () => {
		const lines = drawn('\u05d0\u05d0', {
			indentLeftTwips: signedTwips(150),
			indentRightTwips: signedTwips(300),
			indentStartTwips: signedTwips(300),
		});
		expect(lines).toEqual([{ words: [['\u05d0\u05d0', 60]], rightEdge: 80, indent: undefined }]);
	});

	it('leaves the last line of a left-to-right paragraph at the left', () => {
		expect(drawn('aa', { direction: 'ltr' })[0]?.words).toEqual([['aa', 0]]);
	});
});

describe('layoutParagraph line spacing rules', () => {
	it('scales natural height by the auto multiple', () => {
		const result = layoutParagraph(
			paragraph([{ text: 'x' }], { lineSpacingTwips: signedTwips(360), lineSpacingRule: 'auto' }),
			200,
			measurer,
			noop,
		);
		expect(at(result.lines, 0).heightPx).toBe(30); // 20 * 1.5
	});

	it('uses the exact height regardless of natural line height', () => {
		const result = layoutParagraph(
			paragraph([{ text: 'x' }], { lineSpacingTwips: signedTwips(300), lineSpacingRule: 'exact' }),
			200,
			measurer,
			noop,
		);
		expect(at(result.lines, 0).heightPx).toBe(20); // 300 twips = 20px, smaller than natural but forced
	});

	it('uses at-least as a floor over the natural height', () => {
		const tall = layoutParagraph(
			paragraph([{ text: 'x' }], {
				lineSpacingTwips: signedTwips(450),
				lineSpacingRule: 'atLeast',
			}),
			200,
			measurer,
			noop,
		);
		expect(at(tall.lines, 0).heightPx).toBe(30);
		const short = layoutParagraph(
			paragraph([{ text: 'x' }], {
				lineSpacingTwips: signedTwips(150),
				lineSpacingRule: 'atLeast',
			}),
			200,
			measurer,
			noop,
		);
		expect(at(short.lines, 0).heightPx).toBe(20);
	});
});

describe('layoutParagraph baselines', () => {
	// Ascent is 80% of a line height proportional to font size.
	const sized: TextMeasurer = {
		widthOf: (text) => text.length * 10,
		lineHeightOf: (font) => font.sizePx * 1.25,
	};

	it('scales both sides of the baseline when text is set below single spacing', () => {
		const result = layoutParagraph(
			paragraph([{ text: 'Title', fontSizePt: 24 }], {
				lineSpacingTwips: signedTwips(216),
				lineSpacingRule: 'auto',
			}),
			400,
			sized,
			noop,
		);
		const line = at(result.lines, 0);
		expect(line.heightPx).toBe(36);
		expect(line.baselinePx).toBeCloseTo(28.8);
	});

	it('aligns fragments of different sizes on one baseline, with extra spacing below (#360)', () => {
		const result = layoutParagraph(
			paragraph(
				[
					{ text: 'Big ', fontSizePt: 24 },
					{ text: 'small', fontSizePt: 12 },
				],
				{
					lineSpacingTwips: signedTwips(480),
					lineSpacingRule: 'auto',
				},
			),
			400,
			sized,
			noop,
		);
		const line = at(result.lines, 0);
		// 24pt = 32px → 40px natural (32 above, 8 below); double spacing doubles it to 80px and,
		// as in Word, puts the extra 40px below the text.
		expect(line.heightPx).toBe(80);
		expect(line.baselinePx).toBe(32);
		expect(line.extraBelowPx).toBe(40);
		const big = at(line.fragments, 0);
		const small = at(line.fragments, 2);
		expect(big.topPx! + big.boxHeightPx! * 0.8).toBe(32);
		expect(small.topPx! + small.boxHeightPx! * 0.8).toBe(32);
	});

	it('keeps at-least spacing above the text (#360)', () => {
		const line = at(
			layoutParagraph(
				paragraph([{ text: 'Big', fontSizePt: 24 }], {
					lineSpacingTwips: signedTwips(1200),
					lineSpacingRule: 'atLeast',
				}),
				400,
				sized,
				noop,
			).lines,
			0,
		);
		expect(line.heightPx).toBe(80);
		expect(line.baselinePx).toBe(72);
		expect(line.extraBelowPx).toBeUndefined();
	});

	it('raises superscripts and sits inline pictures on the baseline', () => {
		const result = layoutParagraph(
			paragraph([
				{ text: 'x', fontSizePt: 12 },
				{ text: '2', fontSizePt: 12, script: 'super' },
				{
					text: '',
					object: { partName: 'p', contentType: 'image/png', widthPx: 10, heightPx: 30 },
				},
			]),
			400,
			sized,
			noop,
		);
		const line = at(result.lines, 0);
		const x = at(line.fragments, 0);
		const two = at(line.fragments, 1);
		const picture = at(line.fragments, 2);
		const baseline = line.baselinePx!;
		expect(x.topPx! + x.boxHeightPx! * 0.8).toBeCloseTo(baseline);
		expect(two.topPx! + two.boxHeightPx! * 0.8).toBeCloseTo(baseline - 0.33 * 16);
		expect(picture.topPx).toBeCloseTo(baseline - 30);
	});

	it.each([
		[10.5, 7],
		[11, 7],
		[11.5, 7.5],
		[12, 8],
	] as const)('measures Word script text at %s pt using a %s pt font', (sourceSize, wordSize) => {
		const shape: TextMeasurer = {
			widthOf: (text, font) => text.length * font.sizePx,
			lineHeightOf: (font) => font.sizePx,
		};
		const result = layoutParagraph(
			paragraph([
				{ text: 'A', fontSizePt: sourceSize, script: 'super' },
				{ text: 'B', fontSizePt: sourceSize, script: 'sub' },
			]),
			100,
			shape,
			noop,
		);
		const [raised, lowered] = at(result.lines, 0).fragments;
		expect(raised!.widthPx * 0.75).toBeCloseTo(wordSize);
		expect(lowered!.widthPx * 0.75).toBeCloseTo(wordSize);
	});

	it('adds multiple spacing below an inline picture using the font line height', () => {
		const picture = {
			text: '',
			fontSizePt: 12,
			object: { partName: 'p', contentType: 'image/png', widthPx: 10, heightPx: 80 },
		};
		const spacing = { lineSpacingTwips: signedTwips(480), lineSpacingRule: 'auto' as const };
		const pictureOnly = layoutParagraph(paragraph([picture], spacing), 400, sized, noop);
		const withText = layoutParagraph(
			paragraph([picture, { text: 'Label', fontSizePt: 18 }], spacing),
			400,
			sized,
			noop,
		);
		expect(at(pictureOnly.lines, 0)).toMatchObject({
			heightPx: 100,
			baselinePx: 80,
			extraBelowPx: 20,
		});
		expect(at(withText.lines, 0)).toMatchObject({
			heightPx: 116,
			baselinePx: 80,
			extraBelowPx: 30,
		});
	});

	it('spaces a line holding an inline chart like a picture, not by a multiple of the chart', () => {
		const drawing = (chart: { label: string; shape?: true }) => ({
			text: '',
			fontSizePt: 12,
			object: {
				partName: 'c',
				contentType: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
				widthPx: 10,
				heightPx: 80,
				chart,
			},
		});
		const spacing = { lineSpacingTwips: signedTwips(480), lineSpacingRule: 'auto' as const };
		const chart = layoutParagraph(
			paragraph([drawing({ label: 'Chart' })], spacing),
			400,
			sized,
			noop,
		);
		expect(at(chart.lines, 0)).toMatchObject({ heightPx: 100, baselinePx: 80, extraBelowPx: 20 });
		const shape = layoutParagraph(
			paragraph([drawing({ label: 'Shape', shape: true })], spacing),
			400,
			sized,
			noop,
		);
		expect(at(shape.lines, 0).heightPx).toBeGreaterThan(100);
	});

	it('raises an inline picture by its run position', () => {
		const picture = (partName: string, heightPx: number, positionPx?: number) => ({
			text: '',
			fontSizePt: 12,
			...(positionPx === undefined ? {} : { positionPx }),
			object: { partName, contentType: 'image/png', widthPx: 10, heightPx },
		});
		const result = layoutParagraph(
			paragraph([picture('p', 30), picture('q', 100), picture('r', 30, 60)]),
			400,
			sized,
			noop,
		);
		// Word 16: a 30 px picture raised 60 px sits 60 px above the baseline, inside the 100 px line.
		const line = at(result.lines, 0);
		const baseline = line.baselinePx!;
		expect(line.heightPx).toBe(100);
		expect(at(line.fragments, 2).topPx).toBeCloseTo(baseline - 90, 6);
		expect(at(line.fragments, 0).topPx).toBeCloseTo(baseline - 30, 6);
	});

	it('lowers an inline picture by a negative run position, line depth included', () => {
		const picture = (partName: string, positionPx?: number) => ({
			text: '',
			fontSizePt: 12,
			...(positionPx === undefined ? {} : { positionPx }),
			object: { partName, contentType: 'image/png', widthPx: 10, heightPx: 30 },
		});
		const result = layoutParagraph(paragraph([picture('p'), picture('q', -20)]), 400, sized, noop);
		// The lowered picture hangs 20 px below the baseline and the line grows to hold it.
		const line = at(result.lines, 0);
		const baseline = line.baselinePx!;
		expect(at(line.fragments, 1).topPx).toBeCloseTo(baseline - 10, 6);
		expect(line.heightPx).toBeGreaterThanOrEqual(50 - 1e-6);
	});

	it('keeps a legacy check box with a run position in its own line box', () => {
		const box = (positionPx?: number) => ({
			text: '',
			fontSizePt: 12,
			...(positionPx === undefined ? {} : { positionPx }),
			object: {
				partName: '',
				contentType: '',
				widthPx: 18,
				heightPx: 16,
				descentPx: 2.4,
				formCheckbox: true as const,
			},
		});
		const [plain, raised] = [box(), box(40)].map((run) =>
			at(layoutParagraph(paragraph([run]), 400, sized, noop).lines, 0),
		);
		// The box is drawn where the line reserves room for it: no part of it above the line.
		expect(at(raised!.fragments, 0).topPx).toBe(at(plain!.fragments, 0).topPx);
		expect(at(raised!.fragments, 0).topPx ?? -1).toBeGreaterThanOrEqual(-1e-6);
	});

	it('does not move an equation by the enclosing run position', () => {
		const equation = {
			text: '',
			fontSizePt: 12,
			object: {
				partName: '',
				contentType: '',
				widthPx: 40,
				heightPx: 34,
				descentPx: 7,
				chart: { label: 'equation', equation: true as const },
			},
		};
		const placed = (positionPx: number) =>
			at(layoutParagraph(paragraph([{ ...equation, positionPx }]), 400, sized, noop).lines, 0);
		const normal = placed(0);
		const raised = placed(40);
		expect(raised.heightPx).toBe(normal.heightPx);
		expect(at(raised.fragments, 0).topPx).toBe(at(normal.fragments, 0).topPx);
	});

	it('gives a picture alone on its line at least the height of its font', () => {
		const picture = (heightPx: number) =>
			paragraph([
				{
					text: '',
					fontSizePt: 12,
					object: { partName: 'p', contentType: 'image/png', widthPx: 10, heightPx },
				},
			]);
		// Word 16: a thin picture takes the 20 px line of its 12 pt font, a tall one only its height.
		expect(at(layoutParagraph(picture(8), 400, sized, noop).lines, 0)).toMatchObject({
			heightPx: 20,
			baselinePx: 16,
		});
		expect(at(layoutParagraph(picture(40), 400, sized, noop).lines, 0)).toMatchObject({
			heightPx: 40,
			baselinePx: 40,
		});
	});

	it('uses box-size font metrics only for a fixed-size legacy check box', () => {
		const box = (sizePt: number, fixed = true) =>
			paragraph([
				{
					text: '',
					fontSizePt: 11,
					object: {
						partName: '',
						contentType: '',
						widthPx: (sizePt * 4 * 1.14) / 3,
						heightPx: (sizePt * 4) / 3,
						descentPx: (sizePt * 4 * 0.15) / 3,
						formCheckbox: true,
						...(fixed ? { fixedFormCheckboxSize: true } : {}),
					},
				},
				{ text: ' label', fontSizePt: 8 },
			]);
		// Word 16: an 11 pt box in an 11 pt run takes an 11 pt line (Calibri: 13.4 pt, not the box's
		// 11 pt); a box sized to 30 pt takes a 30 pt line.
		expect(at(layoutParagraph(box(11), 400, sized, noop).lines, 0).heightPx).toBeCloseTo(
			(11 * 4 * 1.25) / 3,
			6,
		);
		expect(at(layoutParagraph(box(11, false), 400, sized, noop).lines, 0).heightPx).toBeLessThan(
			(11 * 4 * 1.25) / 3,
		);
		expect(at(layoutParagraph(box(30), 400, sized, noop).lines, 0).heightPx).toBeCloseTo(
			(30 * 4 * 1.25) / 3,
			6,
		);
	});
});
