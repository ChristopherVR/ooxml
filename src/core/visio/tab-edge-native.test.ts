import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { parseVsdx } from './parser';
import { layoutVisioText } from './text-block';
import { designTextMeasurer } from './text-extent';
import { placeVisioLine } from './ui/line-parts';

const file = new URL('./__fixtures__/tab-edge-native.vsdx', import.meta.url);
const { pages } = await parseVsdx(readFileSync(file));

/** The lines Visio broke the text into, and how far each part is behind the one before it, in em. */
const VISIO: Record<string, [text: string, ...gaps: number[]][]> = {
	'Left inside': [['A|08.20', 14.453]],
	'Left at the edge': [['A'], ['|08.', 16.56], ['20']],
	'Left outside': [['A|08.20', 3.585]],
	'Centre inside': [['A|08.20', 13.922]],
	'Centre at the edge': [['A|08.20', 14.83]],
	'Centre on the edge': [['A|08.20', 14.83]],
	'Centre outside': [['A|08.20', 3.585]],
	'Right on the edge': [['A|08.20', 14.83]],
	'Right outside': [['A|08.20', 3.585]],
	'Decimal at the edge': [['A|08.20', 14.83]],
	'Decimal outside': [['A|08.20', 3.585]],
	Words: [['A|one two three', 11.273]],
	'Too many words': [['A long line of text here|one two three', 1.99]],
	'Two stops': [['A|b|08.20', 6.533, 7.741]],
	'Next stop outside': [['A long line of text here with|08.20', 0.749]],
	'Text up to the stop': [['A long line of text here and th|08.20', 2.489]],
};

it.each(Object.entries(VISIO))('places text as Visio does: %s', (name, expected) => {
	const { text } = pages[0]!.shapes.find((shape) => shape.name === name)!;
	const measure = designTextMeasurer.width;
	const { lines } = layoutVisioText(text, { measure: (value, run) => measure(value, run)! });
	expect(
		lines.map(({ runs }) => runs.map((run) => run.text.replaceAll('\t', '|')).join('')),
	).toEqual(expected.map(([content]) => content));
	for (const [index, [, ...gaps]] of expected.entries()) {
		const { runs, start, end, tabs = [] } = lines[index]!;
		const parts = placeVisioLine(
			{
				runs,
				align: 'left',
				direction: 'ltr',
				last: true,
				left: start,
				room: end - start,
				tabs: { stops: tabs, origin: -start, spacing: text.defaultTabStop ?? 0.5 },
			},
			(value, run) => measure(value, run)!,
		);
		const from = parts.length - gaps.length;
		gaps.forEach((gap, tab) => {
			const before = parts[from + tab - 1];
			const { x } = parts[from + tab]!;
			expect((x - (before ? before.x + before.width : 0)) / (10 / 72)).toBeCloseTo(gap, 1);
		});
	}
});

/** Where the last text of a line ends, in inches, with these stops in the box of the drawing. */
function lastEnds(
	words: string,
	tabs: [position: number, align: 'left' | 'center' | 'right'][],
	indentRight: number,
	marginRight = 0,
) {
	const source = pages[0]!.shapes.find((shape) => shape.name === 'Right on the edge')!.text;
	const text = {
		...source,
		plainText: words,
		runs: [{ ...source.runs[0]!, text: words }],
		margins: { ...source.margins, right: marginRight },
		paragraphs: [
			{
				...source.paragraphs![0]!,
				end: words.length,
				indentRight,
				tabs: tabs.map(([position, align]) => ({ position, align })),
			},
		],
	};
	const width = (value: string, run: Parameters<typeof designTextMeasurer.width>[1]) =>
		designTextMeasurer.width(value, run)!;
	const { lines } = layoutVisioText(text, { measure: width });
	return lines.map(({ runs, start, end, tabs: stops = [] }) => {
		const line = {
			runs,
			align: 'left' as const,
			direction: 'ltr' as const,
			last: true,
			left: start,
			room: end - start,
			tabs: { stops, origin: -start, spacing: text.defaultTabStop ?? 0.5 },
		};
		const last = placeVisioLine(line, width).at(-1);
		return last && last.x + last.width;
	});
}

// Measured in Visio 16 with the same box: only the edge of the box leaves a stop out, not the indent.
it.each([
	['right', 2.2, 0.4, 0, 2.1],
	['right', 2.3, 0.4, 0, 2.1],
	['right', 2.5, 0.4, 0, 2.1],
	['center', 2.3, 0.8, 0, 1.7],
	['center', 2.49, 0.8, 0, 1.7],
	['right', 2.2, 0.3, 0.2, 2],
] as const)(
	'keeps a %s stop at %s in inside an indent of %s and a margin of %s',
	(align, position, indent, margin, end) => {
		const ends = lastEnds('Price\t1234.50', [[position, align]], indent, margin);
		expect(ends).toHaveLength(1);
		expect(ends[0]).toBeCloseTo(end, 2);
	},
);

it('leaves a stop past the box out where the text has a right indent', () => {
	const plain = lastEnds('Price\t1234.50', [], 0.4);
	expect(plain).toHaveLength(1);
	expect(plain[0]).toBeLessThan(1.5);
	expect(lastEnds('Price\t1234.50', [[2.6, 'right']], 0.4)).toEqual(plain);
	expect(lastEnds('Price\t1234.50', [[2.4, 'right']], 0.3, 0.2)).toEqual(
		lastEnds('Price\t1234.50', [], 0.3, 0.2),
	);
	expect(lastEnds('Price\t1234.50', [[2.7, 'right']], -0.4)).toEqual(
		lastEnds('Price\t1234.50', [], -0.4),
	);
});

it('puts text at a left stop inside the right indent on the next line', () => {
	const number = lastEnds('1234.50', [], 0.4)[0];
	expect(lastEnds('Price\t1234.50', [[2.3, 'left']], 0.4)).toEqual([expect.any(Number), number]);
	// A second tab takes a line of its own.
	expect(lastEnds('Price\t\t1234.50', [[2.3, 'left']], 0.4)).toHaveLength(3);
	// At a stop with some room left, the tab goes to the next line with the text, as before.
	expect(lastEnds('Price\t1234.50', [[2, 'left']], 0.4)).toHaveLength(3);
});
