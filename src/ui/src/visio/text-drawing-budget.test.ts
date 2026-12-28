import type { VisioText, VisioTextRun } from 'ooxml-core/visio';
import { expect, it } from 'vitest';
import { renderText } from './render-text';
import { createTextLayoutBudget, type TextLayoutBudget } from './text-layout';

const ASIAN = [0.066, 0.074, 0.232, 0.051, 0.785, 0.359, 0.359, 0.5, 0.859, 1] as const;
const LATIN = [0.106, 0.073, 0.234, 0.05, 0.832, 0.251, 0.276] as const;
const textOf = (value: string, extra: Partial<VisioTextRun>, vertical: boolean): VisioText => {
	const run: VisioTextRun = {
		text: value,
		fontFamily: 'Arial',
		fontSize: 0.1,
		color: '#000000',
		bold: false,
		italic: false,
		underline: false,
		letterLines: LATIN,
		hanLines: ASIAN,
		kanaLines: ASIAN,
		hangulLines: ASIAN,
		...extra,
	};
	return {
		plainText: value,
		runs: [run],
		fontFamily: 'Arial',
		fontSize: 0.1,
		color: '#000000',
		horizontalAlign: 'left',
		verticalAlign: 'top',
		transform: [1, 0, 0, 1, 0, 0],
		width: 20,
		height: 20,
		margins: { left: 0, right: 0, top: 0, bottom: 0 },
		...(vertical && { vertical }),
	};
};
const LINES = { doubleUnderline: true, overline: true, doubleStrikethrough: true } as const;

/** Five texts of a page, `length` characters each. */
function drawPage(
	letters: string,
	extra: Partial<VisioTextRun>,
	vertical: boolean,
	length: number,
	budget: TextLayoutBudget,
) {
	const value = letters.repeat(Math.floor(length / letters.length));
	const warnings = new Set<string>();
	const groups = Array.from({ length: 5 }, () =>
		renderText(textOf(value, extra, vertical), warnings, budget),
	);
	// None of it is left out, and there is room for the rest of the page.
	const shown = groups.at(-1)!.textContent!.replace(/\s/g, '');
	expect(shown.toUpperCase()).toBe(value.replace(/\s/g, '').toUpperCase());
	expect([...warnings].filter((warning) => /omitted/.test(warning))).toEqual([]);
	expect([...warnings]).toContainEqual(expect.stringContaining('more simply'));
	expect(renderText(textOf('last', {}, false), new Set(), budget).textContent).toBe('last');
	return groups.reduce((sum, group) => sum + group.querySelectorAll('*').length, 0);
}

// A few kilobytes of a drawing can hold such text, and each letter took several elements.
it.each([
	['upright letters', '\u65e5\u672c ', {}, true],
	['turned and upright letters', 'a\u65e5', {}, true],
	['turned and upright letters with lines', 'a\u65e5', LINES, true],
	['letters of two fonts with lines', 'a\u65e5', LINES, false],
	['letters of two directions', 'a\u05d0', {}, false],
	['letters between tabs', 'a\t', {}, false],
	['small capitals', 'aA', { textCase: 'small-caps' }, false],
] as const)('bounds the elements of %s', (_, letters, extra, vertical) => {
	const budget = createTextLayoutBudget({ maxFragments: 1000, maxShapeFragments: 500 });
	// Two or three for a fragment, and a few for each of the lines drawn whole.
	expect(drawPage(letters, extra, vertical, 5000, budget)).toBeLessThan(3500);
});

it('draws a page of the longest texts with a bounded number of elements', () => {
	const count = drawPage('a\u65e5', LINES, true, 49_000, createTextLayoutBudget());
	expect(count).toBeLessThan(90_000);
});

it('draws a whole row of vertical text beside the middle of its line where there is no room', () => {
	const budget = createTextLayoutBudget();
	const value = textOf('ab\u65e5', {}, true);
	const [turned] = renderText(value, new Set(), budget).querySelectorAll('text');
	budget.drawing.reserveFragment(budget.limits.maxFragments - budget.drawing.fragments);
	const texts = renderText(value, new Set(), budget).querySelectorAll('text');
	expect(texts).toHaveLength(1);
	const place = /translate\(\S+ (\S+)\)/.exec(turned!.parentElement!.getAttribute('transform')!)!;
	const row = texts[0]!.querySelector('tspan')!;
	expect(Number(row.getAttribute('y'))).toBeCloseTo(Number(place[1]), 9);
	expect(row.textContent).toBe('ab\u65e5');
});

it('gives whole lines of two directions text elements of their own', () => {
	const budget = createTextLayoutBudget();
	budget.drawing.reserveFragment(budget.limits.maxFragments);
	const textsOf = (value: string) =>
		[...renderText(textOf(value, {}, false), new Set(), budget).querySelectorAll('text')].map(
			(text) => text.textContent,
		);
	expect(textsOf('a\u05d0\nb\u05d0')).toEqual(['a\u05d0', 'b\u05d0']);
	expect(textsOf('ab\ncd')).toEqual(['abcd']);
});

it('measures ideographs of two fonts for vertical text apart', () => {
	const budget = createTextLayoutBudget();
	const wide = [...ASIAN.slice(0, 9), 1.5] as unknown as typeof ASIAN;
	const ends = [ASIAN, wide].map((hanLines) => {
		const group = renderText(textOf('\u65e5a', { hanLines }, true), new Set(), budget);
		return group.querySelectorAll('text')[1]!.parentElement!.getAttribute('transform');
	});
	expect(ends[0]).toContain('translate(0.1 ');
	expect(ends[1]).toContain('translate(0.15');
});

it('leaves room for the letters of other texts beside a very long one', () => {
	const budget = createTextLayoutBudget({ maxFragments: 1000, maxShapeFragments: 500 });
	renderText(textOf('a\u65e5'.repeat(1000), {}, true), new Set(), budget);
	const warnings = new Set<string>();
	const next = renderText(textOf('ab\u65e5', {}, true), warnings, budget);
	expect(next.querySelectorAll('text').length).toBeGreaterThan(1);
	expect([...warnings].filter((warning) => warning.includes('more simply'))).toEqual([]);
});

it('keeps lines in reading order around one that is drawn in parts', () => {
	const apart = { fontScale: 0.5 };
	const text = textOf('one\ntwo\nend', {}, false);
	const [run] = text.runs;
	const runs = ['one\n', 'two', '\nend'].map((value, index) => ({
		...run!,
		text: value,
		...(index === 1 && apart),
	}));
	const group = renderText({ ...text, runs }, new Set());
	expect([...group.querySelectorAll('text')].map((node) => node.textContent)).toEqual([
		'one',
		'two',
		'end',
	]);
});
