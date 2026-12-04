import { describe, expect, it } from 'vitest';
import { layoutSections } from './page-flow';
import type { LayoutTableRow } from './input';
import { printBlockPages } from './print-block-pages';

const measurer = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 20 };
const row = (id: string, isHeader: boolean): LayoutTableRow => ({
	isHeader,
	cells: [{ paragraphs: [{ kind: 'paragraph', id, runs: [{ text: id }] }] }],
});

describe('printBlockPages', () => {
	it('locates a repeated header row paragraph on the page where the row is first placed', () => {
		const result = layoutSections(
			{
				sections: [
					{
						page: {
							widthPx: 200,
							heightPx: 60,
							marginTopPx: 0,
							marginRightPx: 0,
							marginBottomPx: 0,
							marginLeftPx: 0,
						},
						blocks: [
							{
								kind: 'table',
								id: 'table',
								rows: [row('head', true), ...['a', 'b', 'c', 'd', 'e'].map((id) => row(id, false))],
							},
						],
					},
				],
			},
			measurer,
		);
		// The header is drawn again at the top of every later page.
		expect(result.pages.length).toBeGreaterThan(2);
		const repeats = result.pages.flatMap((page) =>
			page.columns.flatMap((column) =>
				column.blocks.flatMap((block) =>
					block.kind === 'table' ? block.rows.filter((item) => item.repeated) : [],
				),
			),
		);
		expect(repeats).toHaveLength(result.pages.length - 1);

		const pageOf = printBlockPages(result);
		expect(pageOf('head')).toBe(0);
		expect(pageOf('head', 0)).toBe(0);
		expect(pageOf('head', 4)).toBe(0);
		expect(pageOf('e', 0)).toBe(result.pages.length - 1);
	});
});
