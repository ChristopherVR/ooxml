import { describe, expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { courier, layOutCase, pageDifferences, wordTableCases } from '../test-support/word-tables';
import type { WordPage } from '../test-support/word-tables';
import { exportDocxPdf } from './index';

const casesOf = (name: string) =>
	wordTableCases(new URL(`../__fixtures__/table-cell-spacing/${name}.json`, import.meta.url));
const cases = { ...casesOf('word-tables'), ...casesOf('word-mixed-spacing') };

/** The lines and fills of each page: a filled box in a line colour is a line. */
async function exportedPages(name: string): Promise<WordPage[]> {
	const { model } = await layOutCase(cases[name]!);
	const pdf = await openPdf((await exportDocxPdf(model, { measurer: courier })).bytes);
	const lineColors = new Set(cases[name]!.pages!.flatMap(({ lines }) => lines.map(([c]) => c)));
	return Promise.all(
		Array.from({ length: pdf.pageCount }, async (_, index) => {
			const page: WordPage = { lines: [], fills: [], texts: [] };
			for (const { color, lineWidth, stroked, x0, y0, x1, y1 } of (await pdf.page(index)).rules) {
				const hex = color.replace('#', '').toUpperCase();
				const half = stroked ? lineWidth / 2 : 0;
				if (!lineColors.has(hex)) page.fills.push([hex, x0, y0, x1, y1]);
				else if (x1 - x0 < y1 - y0) page.lines.push([hex, 'V', x0 - half, y0, y1]);
				else page.lines.push([hex, 'H', y0 - half, x0, x1]);
			}
			return page;
		}),
	);
}

describe('PDF export of tables with cell spacing', () => {
	it.each(['tbl120', 'shd', 'vmerge', 'span', 'nested', 'rowdiff', 'split', 'styledtr', 'center'])(
		'%s has the lines and fills of the PDF that Word exports',
		async (name) => {
			const pages = await exportedPages(name);
			const word = cases[name]!.pages!;
			expect(pages).toHaveLength(word.length);
			for (const [index, page] of word.entries())
				expect(pageDifferences({ ...page, texts: [] }, pages[index]!)).toEqual([]);
		},
	);

	// A merge is as wide in each row as the spacing of that row leaves it.
	it.each(['mix20-120-60-b4', 'mixL120-20-60-b4', 'mix60-None-None-b4', 'mixL60-None-None-b4'])(
		'%s has the lines of the PDF that Word exports',
		async (name) => {
			const [page] = await exportedPages(name);
			const word = cases[name]!.pages![0]!;
			const lines = ({ lines }: WordPage): WordPage => ({ lines, fills: [], texts: [] });
			expect(pageDifferences(lines(word), lines(page!))).toEqual([]);
		},
	);
});
