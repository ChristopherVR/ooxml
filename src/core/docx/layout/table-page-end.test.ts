import { describe, expect, it } from 'vitest';
import {
	drawnLines,
	layOutCase,
	pageDifferences,
	wordTableCases,
	type WordTableCase,
} from '../test-support/word-tables';
import type { LayoutResult } from './result';

// Tables that a page cuts, mostly with a vertical merge, against the texts of Word 16's PDF.
const cases = Object.entries(
	wordTableCases(new URL('../__fixtures__/table-page-end/word-tables.json', import.meta.url)),
) as [string, WordTableCase & Required<Pick<WordTableCase, 'pages'>>][];

/** Cases that Word lays out in another way; see the README of the fixtures. */
const DIFFERENT = new Set([
	'onlybot-568.0-m15',
	'ownBot-568.5-m15',
	'ownBotNextNil-568.5-m15',
	'cslong-560-m14',
	'merges-cs-keep-m15',
]);

/** The top of the lowest border of the table on a page, in points. */
function lastRule(layout: LayoutResult, page: number): number {
	const { columns, marginTopPx } = layout.pages[page]!;
	const table = columns[0]!.blocks.find((block) => block.kind === 'table');
	if (table?.kind !== 'table') return 0;
	const row = table.rows.at(-1)!;
	const border = Math.max(0, ...row.geometry!.map((cell) => cell.borders?.bottom?.widthPx ?? 0));
	return (marginTopPx + table.yPx + row.yPx + row.heightPx - border) * 0.75;
}

describe('a table that the end of a page cuts', () => {
	it.each(cases.filter(([name]) => !DIFFERENT.has(name)))('%s', async (_name, entry) => {
		const { layout } = await layOutCase(entry);
		const pages = drawnLines(layout);
		expect(pages).toHaveLength(entry.pages.length);
		// The first line has an exact height, which Word and the test helper place differently.
		const only = (texts: (typeof pages)[number]) => ({
			lines: [],
			fills: [],
			texts: texts.filter(([text]) => text !== 'fill'),
		});
		for (const [index, { texts, lines }] of entry.pages.entries()) {
			expect(pageDifferences(only(texts), only(pages[index]!))).toEqual([]);
			if (!lines.length || entry.body.includes('"double"')) continue;
			const lowest = Math.max(...lines.map(([, , y]) => y));
			expect(Math.abs(lastRule(layout, index) - lowest)).toBeLessThan(0.7);
		}
	});

	it.each(cases)('keeps the text of %s above the bottom margin', async (_name, entry) => {
		const { layout } = await layOutCase(entry);
		const bottoms = drawnLines(layout).flatMap((texts) => texts.map(([, , y]) => y));
		expect(Math.max(...bottoms)).toBeLessThan(720);
	});
});
