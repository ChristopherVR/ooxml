import { expect, it } from 'vitest';
import { visioDisplayText, type VisioText, type VisioTextRun } from 'ooxml-core/visio';
import { mixedFontRise } from './paragraph-layout';
import { renderText } from './render-text';
import { createTextLayoutBudget } from './text-layout';

const run = (text: string, extra: Partial<VisioTextRun> = {}): VisioTextRun => ({
	text,
	fontFamily: 'Arial',
	fontSize: 0.15,
	color: '#000000',
	bold: false,
	italic: false,
	underline: false,
	...extra,
});
const text = (runs: VisioTextRun[]): VisioText => ({
	plainText: runs.map((item) => item.text).join(''),
	runs,
	fontFamily: 'Arial',
	fontSize: 0.15,
	color: '#000000',
	horizontalAlign: 'left',
	verticalAlign: 'top',
	transform: [1, 0, 0, 1, 0, 0],
	width: 4,
	height: 1,
	margins: { left: 0, right: 0, top: 0, bottom: 0 },
});

it('draws case, letter spacing and super/subscript runs and restores the baseline', () => {
	const group = renderText(
		text([
			run('E=mc'),
			run('2', { position: 'superscript' }),
			run(' word', { textCase: 'all-caps', letterSpacing: 0.02 }),
			run('x', { textCase: 'small-caps' }),
		]),
		new Set(),
	);
	const spans = [...group.querySelectorAll('tspan tspan')];
	expect(spans.map((span) => span.textContent)).toEqual(['E=mc', '2', ' WORD', 'X']);
	expect(Number(spans[1]!.getAttribute('font-size'))).toBeCloseTo(0.0975);
	expect(Number(spans[1]!.getAttribute('dy'))).toBeCloseTo(-0.0716, 3);
	expect(Number(spans[2]!.getAttribute('dy'))).toBeCloseTo(0.0716, 3);
	expect(spans[2]!.getAttribute('letter-spacing')).toBe('0.02');
	// Visio 16 draws small caps as capitals at 0.8 of the size, not as the font's small-cap glyphs.
	expect(Number(spans[3]!.getAttribute('font-size'))).toBeCloseTo(0.12);
	expect(spans[3]!.hasAttribute('font-variant')).toBe(false);
});

it('fills the text background with one rectangle behind all lines', () => {
	const value = { ...text([run('one\nlonger line')]), backgroundColor: '#ff0000' };
	const group = renderText({ ...value, verticalAlign: 'middle' }, new Set());
	const [rectangle, ...others] = group.querySelectorAll('rect');
	expect(others).toEqual([]);
	// Two lines of 1.2 times 0.15, centred in the box, as wide as the longer one.
	expect(Number(rectangle!.getAttribute('height'))).toBeCloseTo(0.36);
	expect(Number(rectangle!.getAttribute('y'))).toBeCloseTo(0.32);
	expect(Number(rectangle!.getAttribute('width'))).toBeCloseTo(11 * 0.15 * 0.55);
});

it('draws initial capitals without touching the letters after an apostrophe', () => {
	expect(visioDisplayText("it's a test", { textCase: 'initial-caps' })).toBe("It's A Test");
});

it('keeps the space where a line wraps in the text, but out of its alignment', () => {
	for (const horizontalAlign of ['left', 'center', 'right'] as const) {
		const value = { ...text([run('Typed on canvas')]), width: 0.8, horizontalAlign };
		const lines = [...renderText(value, new Set()).querySelectorAll('text > tspan')];
		expect(lines.map((line) => line.textContent).join('')).toBe('Typed on canvas');
		if (horizontalAlign === 'left') continue;
		expect(lines.map((line) => line.textContent)).toEqual(['Typed on', ' ', 'canvas']);
		// It starts where the letters end.
		const end = 0.8 / (horizontalAlign === 'center' ? 2 : 1);
		const half = horizontalAlign === 'center' ? (8 * 0.15 * 0.55) / 2 : 0;
		expect(Number(lines[1]!.getAttribute('x'))).toBeCloseTo(end + half);
		expect(lines[1]!.getAttribute('y')).toBe(lines[0]!.getAttribute('y'));
	}
});

it('sizes and moves superscript and subscript by the numbers of their font', () => {
	const calibri = { fontFamily: 'Calibri', positionSize: 0.667 };
	const group = renderText(
		text([
			run('a', { position: 'superscript', positionShift: 0.3, ...calibri }),
			run('b', { position: 'subscript', positionShift: -0.14, ...calibri }),
		]),
		new Set(),
	);
	const [up, down] = group.querySelectorAll('tspan tspan');
	expect(Number(up!.getAttribute('font-size'))).toBeCloseTo(0.1);
	expect(Number(up!.getAttribute('dy'))).toBeCloseTo(-0.045);
	expect(Number(down!.getAttribute('dy'))).toBeCloseTo(0.045 + 0.021);
});

it('puts the lines of mixed fonts and the background behind them where the fonts reach', () => {
	const mixed = text([
		run('one ', { ascent: 0.776 }),
		run('two', { fontFamily: 'Calibri', ascent: 0.75 }),
	]);
	const group = renderText({ ...mixed, backgroundColor: '#ff0000' }, new Set());
	const height = 1.2 * 0.15 * (0.776 + 0.25);
	expect(Number(group.querySelector('rect')!.getAttribute('height'))).toBeCloseTo(height, 6);
	const [line] = group.querySelectorAll('text > tspan');
	expect(Number(line!.getAttribute('y'))).toBeCloseTo(height * 0.75, 6);
	expect(mixedFontRise(mixed)).toBeCloseTo(1.026, 6);
	expect(mixedFontRise(text([run('one'), run('two', { bold: true })]))).toBe(1);
});

/** What Visio 16 takes for Arial and the Asian letters beside it. */
const RAISED: Partial<VisioTextRun> = {
	position: 'superscript',
	positionSize: 0.65,
	positionShift: 0.477,
	ascent: 0.776,
	hanAscent: 0.88,
	kanaAscent: 0.88,
	hangulAscent: 0.8,
};
const spans = (group: Element) => [...group.querySelectorAll('text tspan tspan')];
const boxes = (group: Element) =>
	[...group.querySelectorAll('rect.underline')].map((rect) =>
		['x', 'y', 'width', 'height'].map((name) => Number(rect.getAttribute(name))),
	);

it('draws one straight underline below letters raised by different amounts', () => {
	const underlined = { ...RAISED, underline: true };
	const group = renderText(text([run('ab\u6f22cd ', underlined), run('e')]), new Set());
	expect(spans(group).map((span) => span.textContent)).toEqual(['ab', '\u6f22', 'cd ', 'e']);
	expect(spans(group).some((span) => span.hasAttribute('text-decoration'))).toBe(false);
	const [[x, y, width, height] = [], ...others] = boxes(group);
	expect(others).toEqual([]);
	const baseline = Number(group.querySelector('text > tspan')!.getAttribute('y'));
	expect(x).toBeCloseTo(0);
	expect(width).toBeCloseTo((5 * 0.65 + 0.667) * 0.15 * 0.55);
	// That of the letters lowest on the page, the Asian ones, at 0.106 of their size here.
	const middle = y! + height! / 2 - (baseline - 0.3 * 0.15);
	expect(middle).toBeCloseTo(0.106 * 0.667 * 0.15);
});

it('draws every line itself, by the numbers of the font', () => {
	const lines = (extra: Partial<VisioTextRun>) => {
		const group = renderText(text([run('abcd', extra)]), new Set());
		expect(spans(group).some((span) => span.hasAttribute('text-decoration'))).toBe(false);
		const baseline = Number(group.querySelector('text > tspan')!.getAttribute('y'));
		return [...group.querySelectorAll('.letter-lines rect')].map((rect) => [
			rect.getAttribute('class'),
			...['y', 'height'].map((name) => {
				const at = Number(rect.getAttribute(name)) - (name === 'y' ? baseline : 0);
				return Math.round((at / 0.15) * 1000) / 1000;
			}),
		]);
	};
	const letterLines = [0.1, 0.06, 0.25, 0.04, 0.9, 0.25, 0.28] as const;
	expect(lines({ letterLines, underline: true, strikethrough: true, overline: true })).toEqual([
		['underline', 0.07, 0.06],
		['overline', -0.93, 0.06],
		['strikethrough', -0.27, 0.04],
	]);
	expect(lines({ letterLines, doubleUnderline: true, doubleStrikethrough: true })).toEqual([
		['underline', 0.04, 0.03],
		['underline', 0.16, 0.03],
		['strikethrough', -0.31, 0.04],
		['strikethrough', -0.23, 0.04],
	]);
	// Without them those of Arial.
	expect(lines({ underline: true })).toEqual([['underline', 0.069, 0.073]]);
	expect(lines({})).toEqual([]);
});

it('puts that underline under the letters in every alignment and after a tab', () => {
	const underlined = { ...RAISED, underline: true };
	const wide = (5 * 0.65 + 0.667) * 0.15 * 0.55;
	for (const [horizontalAlign, left] of [
		['left', 0],
		['center', 2 - wide / 2],
		['right', 4 - wide],
	] as const) {
		const value = { ...text([run('ab\u6f22cde', underlined)]), horizontalAlign };
		expect(boxes(renderText(value, new Set()))[0]![0]).toBeCloseTo(left);
	}
	const tabbed = renderText(text([run('a\t'), run('b\u6f22', underlined)]), new Set());
	const [, part] = tabbed.querySelectorAll('text > tspan');
	expect(boxes(tabbed)[0]![0]).toBeCloseTo(Number(part!.getAttribute('x')));
	// The spaces of a justified line are wider, and so is a line below them.
	const justified = renderText(
		{
			...text([run('a '), run('b\u6f22 c dddddd', underlined)]),
			width: 0.65,
			horizontalAlign: 'justify',
		},
		new Set(),
	);
	const row = justified.querySelector('text > tspan')!;
	const spacing = Number(row.getAttribute('word-spacing'));
	expect(spacing).toBeGreaterThan(0);
	const [[x, , width] = []] = boxes(justified);
	expect(x).toBeCloseTo(2 * 0.15 * 0.55 + spacing);
	expect(x! + width!).toBeGreaterThan(0.65 - 0.01);
});

it('keeps small capitals, letter spacing and the background of a raised run it cuts', () => {
	const extra = { ...RAISED, letterSpacing: 0.02, textCase: 'small-caps' } as const;
	const group = renderText(
		{ ...text([run('Ab\u6f22c', extra)]), backgroundColor: '#ff0000' },
		new Set(),
	);
	const drawn = spans(group);
	expect(drawn.map((span) => span.textContent)).toEqual(['A', 'B', '\u6f22', 'C']);
	expect(drawn.every((span) => span.getAttribute('letter-spacing') === '0.02')).toBe(true);
	// Without a canvas every letter is as wide, small capitals too.
	const size = (3 * 0.65 + 0.667) * 0.15 * 0.55;
	const [box] = group.querySelectorAll('rect');
	expect(Number(box!.getAttribute('width'))).toBeCloseTo(size + 4 * 0.02);
	expect(Number(box!.getAttribute('height'))).toBeCloseTo(1.2 * 0.15 * (0.88 + 1 - 0.776));
});

it('joins raised letters and the normal ones beside them, but not lowered ones', () => {
	const u = { underline: true, positionSize: 0.65 };
	const raised = { ...u, position: 'superscript', positionShift: 0.477 } as const;
	const lowered = { ...u, position: 'subscript', positionShift: -0.138 } as const;
	const lines = (runs: VisioTextRun[]) => {
		const group = renderText(text(runs), new Set());
		return {
			boxes: boxes(group),
			own: spans(group).map((span) => span.getAttribute('text-decoration')),
			baseline: Number(group.querySelector('text > tspan')!.getAttribute('y')),
		};
	};
	const letter = 0.15 * 0.55;
	const joined = lines([run('E = mc', u), run('2', raised), run(' now', u)]);
	expect(joined.own).toEqual([null, null, null]);
	expect(joined.boxes).toHaveLength(1);
	const [x, y, width, height] = joined.boxes[0]!;
	expect(x).toBe(0);
	expect(width).toBeCloseTo(10.65 * letter);
	// Visio's is 3.16 pt below the baseline of the normal letters at 30 pt.
	const middle = y! + height! / 2 - joined.baseline;
	expect(Math.abs(middle / 0.15 - 3.16 / 30) * 30).toBeLessThan(0.3);
	// H2O has three lines, and a raised letter before the lowered one is in the first.
	const apart = lines([run('H', u), run('2', lowered), run('O', u)]);
	expect(apart.boxes).toHaveLength(3);
	expect(apart.boxes[2]![1]).toBeCloseTo(apart.boxes[0]![1]!);
	expect(apart.boxes[1]![1]).toBeGreaterThan(apart.boxes[0]![1]!);
	const both = lines([run('a', u), run('1', raised), run('2', lowered), run('b', u)]);
	expect(both.boxes.map((box) => box[2])).toEqual(
		[1.65, 0.65, 1].map((width) => expect.closeTo(width * letter)),
	);
	// Another colour is a piece of its own at the same height; letters without a line end it.
	const red = lines([run('a', u), run('1', { ...raised, color: '#ff0000' }), run('b')]);
	expect(red.boxes).toHaveLength(2);
	expect(red.boxes[1]![1]).toBe(red.boxes[0]![1]);
	expect(red.own[2]).toBeNull();
});

it('ends that underline before the spaces at the end of a line', () => {
	const u = { underline: true };
	const raised = { ...u, ...RAISED };
	const width = 2.65 * 0.15 * 0.55;
	const runs = [run('ab', u), run('2', raised), run('  cdefg', u)];
	const wrapped = renderText({ ...text(runs), width: 0.45 }, new Set());
	expect(wrapped.querySelectorAll('text > tspan').length).toBeGreaterThan(1);
	expect(boxes(wrapped)[0]![2]).toBeCloseTo(width);
	const last = renderText(text([run('ab', u), run('2', raised), run('  ', u)]), new Set());
	expect(boxes(last).map((box) => box[2])).toEqual([expect.closeTo(width)]);
});

it('draws that underline with the outline and effects of the letters', () => {
	const value = text([run('ab\u6f22', { ...RAISED, underline: true })]);
	const group = renderText({ ...value, outline: '#00ff00', glow: true }, new Set());
	const [lines, letters] = ['.letter-lines', ':scope > text'].map((selector) =>
		group.querySelector<SVGElement>(selector)!,
	);
	expect(lines!.getAttribute('stroke')).toBe('#00ff00');
	expect(lines!.style.filter).toBe(letters!.style.filter);
	expect(lines!.style.filter).not.toBe('');
	expect(renderText(text([run('ab')]), new Set()).querySelector('.letter-lines')).toBeNull();
});

it('draws those lines within the budget for drawing, or leaves them to the letters', () => {
	const lined = { underline: true, overline: true, doubleStrikethrough: true } as const;
	const value = text([run('ab\u6f22 cd ef', { ...RAISED, ...lined })]);
	const budget = createTextLayoutBudget();
	budget.drawing.reserveFragment(budget.limits.maxFragments);
	const warnings = new Set<string>();
	const tight = renderText(value, warnings, budget);
	expect(boxes(tight)).toEqual([]);
	expect(spans(tight).map((span) => span.getAttribute('text-decoration'))).toEqual(
		Array(3).fill('underline overline line-through double'),
	);
	expect([...warnings]).toContainEqual(expect.stringContaining('more simply'));
	expect(boxes(renderText(value, new Set())).length).toBeGreaterThan(0);
});

it('does not take the start of a line inside a word for the start of a word', () => {
	const extra = { hanAscent: 0.88, kanaAscent: 0.88, hangulAscent: 0.8, ascent: 0.776 };
	const value = {
		...text([run('\u6f22\u6f22\u6f22abc def', { ...extra, textCase: 'initial-caps' })]),
		width: 0.3,
	};
	const lines = [...renderText(value, new Set()).querySelectorAll('text > tspan')];
	const drawn = lines.map((line) => line.textContent!.trim()).filter(Boolean);
	expect(drawn).toEqual(['\u6f22\u6f22\u6f22', 'abc', 'Def']);
});

it('keeps Arabic digits in the order of the letters around them', () => {
	const row = (value: string) =>
		renderText(text([run(value)]), new Set()).querySelector('text > tspan')!;
	expect(row('now \u0663\u0664 ok').getAttribute('unicode-bidi')).toBe('bidi-override');
	expect(row('1\u060c 2').getAttribute('unicode-bidi')).toBe('bidi-override');
	expect(row('now 34 ok').hasAttribute('unicode-bidi')).toBe(false);
});
