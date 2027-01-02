import { describe, expect, it } from 'vitest';
import {
	drawnLines,
	layOutCase,
	pageDifferences,
	wordTableCases,
	type WordTableCase,
} from '../test-support/word-tables';

// Lines beside one object that leaves them little room, against the lines of Word 16's PDF.
const cases = Object.entries(
	wordTableCases(new URL('../__fixtures__/narrow-wrap-sides/word-lines.json', import.meta.url)),
) as [string, WordTableCase & Required<Pick<WordTableCase, 'pages'>>][];

/** Cases that Word lays out in another way; see the README of the fixtures. */
const DIFFERENT = new Set([
	'leftR24-m14',
	'Tight17-m14',
	'sb200-17tight-h30-m15',
	'sb200-17tight-h30-m14',
	'low200-24tight-y20-m14',
	'ftab19-w4-m14',
	'ftabsb30-m14',
]);

describe('lines beside an object with narrow sides', () => {
	it.each(cases.filter(([name]) => !DIFFERENT.has(name)))('%s', async (_name, entry) => {
		const { layout } = await layOutCase(entry);
		const pages = drawnLines(layout);
		expect(pages).toHaveLength(entry.pages.length);
		const only = (texts: (typeof pages)[number]) => ({ lines: [], fills: [], texts });
		for (const [index, { texts }] of entry.pages.entries())
			expect(pageDifferences(only(texts), only(pages[index]!))).toEqual([]);
	});
});
