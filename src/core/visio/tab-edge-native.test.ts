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
