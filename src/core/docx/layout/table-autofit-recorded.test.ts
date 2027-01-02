import { describe, expect, it } from 'vitest';
import { firstTableBox, layOutCase, wordTableCases } from '../test-support/word-tables';
import type { LayoutTableBox } from './result';

// Tables of recorded case files, laid out and compared with the grids that
// Word 16 saved for them (`scripts/docx-word-table-cases.py`).
const fixtures = new URL('../__fixtures__/', import.meta.url);

/** A table that fills the page is 7 twips wider here than in Word, and a nested one up to 10. */
const TOLERANCE = 11;

/** Cases that are laid out another way here; see the README of each folder. */
const DIFFERENT = new Set([
	// 17 twips: Word gives a column that only merged cells cover a few twips of its own.
	'gm-pct-auto',
	// A merged cell above the row with the percentages.
	'C2-p1500-p10002-d60003-auto',
	'C2-p1500-p10002-d60003-d9000',
	// Several columns have to make room for shares below their minimum.
	'Ln-p1000-d1500-p1000-p1000-auto',
	'Lx-p1000-n-p1000-p2000-auto',
	'Ln-n-d1000-p2000-p2600-auto',
	'Ln-p1000-d1500-n-p1000-d9000',
	'Lx-n-d1000-p2000-p2600-d9000',
	'Lx-p1000-d1500-p1000-p2000-auto',
	'Lx-p1000-d1500-n-p1000-d9000',
	// Fixed tables with percentages: beside widths in twips in the same column, over merged cells,
	// or for the grid columns a row leaves empty.
	'auto-f119p-auto',
	'gap-f10g-auto',
	'gap-f130p-p5000',
	'gap-f170d-auto',
	'nested-H-d1500p2000n-iauto',
	'nested-random-n00f30p-auto',
	'nested-random-n0f94p-d4000',
	'nested-random-n00f24p-auto',
	'own-held-out-f19p-p5000',
	'own-held-out-f83p-d4000',
	'own-held-out-f168p-auto',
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

describe.each([
	'table-autofit/word-merged-widths',
	'table-autofit/word-gap-widths',
	'table-autofit/word-mixed-widths',
	'table-autofit/word-percent-merges',
	'table-fixed/word-tables',
])('%s', (file) => {
	const cases = Object.entries(wordTableCases(new URL(`${file}.json`, fixtures)));

	it.each(cases.filter(([name]) => !DIFFERENT.has(name)))('%s', async (_name, entry) => {
		const { layout } = await layOutCase(entry);
		const box = firstTableBox(layout);
		checkEdges(box, entry.grid);
		if (entry.nestedGrid) checkEdges(box.rows[0]!.cellTables![0]![0]!, entry.nestedGrid);
	});
});
