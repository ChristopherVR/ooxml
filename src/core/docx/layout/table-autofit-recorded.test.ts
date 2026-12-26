import { describe, expect, it } from 'vitest';
import { firstTableBox, layOutCase, wordTableCases } from '../test-support/word-tables';
import type { LayoutTableBox } from './result';

// Tables of the case files next to `word-grids.json`, laid out and compared with the grids that
// Word 16 saved for them (`scripts/docx-word-table-cases.py`).
const fixtures = new URL('../__fixtures__/table-autofit/', import.meta.url);

/** A table that fills the page is 7 twips wider here than in Word, and a nested one up to 10. */
const TOLERANCE = 11;

/** Cases that are laid out another way here; see the README of the fixtures. */
const DIFFERENT = new Set([
	// Preferred widths past the text column in compatibility mode 14.
	'm-all-auto-12000-M14',
	// Tables in a cell of a fixed table: Word does not fit them to a cell without a width, and
	// sizes their percentage columns another way.
	'nn-none-fixed',
	'nn-p500-fixed',
	'nn-d1500-fixed',
	'n-pct-fixed',
	'n-mix-fixed',
	// 17 twips: Word gives a column that only merged cells cover a few twips of its own.
	'gm-pct-auto',
]);

const edgesOf = (grid: readonly number[]) => {
	const edges = [0];
	for (const width of grid) edges.push(edges.at(-1)! + width);
	return edges;
};

function checkEdges(box: LayoutTableBox, grid: readonly number[]) {
	const wanted = edgesOf(grid);
	const starts = new Set<number>();
	for (const row of box.rows)
		for (const { xPx } of row.geometry ?? []) starts.add(Math.round(xPx * 15));
	for (const start of starts)
		expect(Math.min(...wanted.map((edge) => Math.abs(edge - start)))).toBeLessThanOrEqual(
			TOLERANCE,
		);
	// The last edge is the end of the table, with half of its border.
	const end = Math.max(
		...box.rows.map((row) => {
			const last = row.geometry!.at(-1)!;
			return (last.xPx + last.widthPx) * 15;
		}),
	);
	expect(Math.abs(end - wanted.at(-1)!)).toBeLessThanOrEqual(TOLERANCE + 10);
}

describe.each(['word-merged-widths', 'word-gap-widths'])('%s', (file) => {
	const cases = Object.entries(wordTableCases(new URL(`${file}.json`, fixtures)));

	it.each(cases.filter(([name]) => !DIFFERENT.has(name)))('%s', async (_name, entry) => {
		const { layout } = await layOutCase(entry);
		const box = firstTableBox(layout);
		checkEdges(box, entry.grid);
		if (entry.nestedGrid) checkEdges(box.rows[0]!.cellTables![0]![0]!, entry.nestedGrid);
	});
});
