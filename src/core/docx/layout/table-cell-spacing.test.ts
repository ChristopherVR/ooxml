import { describe, expect, it } from 'vitest';
import { spacingAdditions, tableCellSpacing } from '../cell-spacing';
import {
	drawnPages,
	firstTableBox,
	layOutCase,
	pageDifferences,
	widestBorder,
	wordTableCases,
	type WordTableCase,
} from '../test-support/word-tables';

const cases = wordTableCases(
	new URL('../__fixtures__/table-cell-spacing/word-tables.json', import.meta.url),
);
const named = Object.entries(cases);
/** Borders of unequal widths, pages cut through merges, and the places of mode 14. */
const edges = wordTableCases(
	new URL('../__fixtures__/table-cell-spacing/word-edges.json', import.meta.url),
);
/** A spacing of 0, merges over rows of different spacing, and where older floating tables stand. */
const mixed = Object.entries(
	wordTableCases(
		new URL('../__fixtures__/table-cell-spacing/word-mixed-spacing.json', import.meta.url),
	),
) as [string, WordTableCase & Required<Pick<WordTableCase, 'pages'>>][];

/** Where each cell of the first row starts in Word: its column, then the space before its box. */
function boxStarts(grid: readonly number[], spacing: number): number[] {
	let edge = 0;
	return grid.map((width, column) => {
		const start = edge + spacing * (column ? 1 : 2);
		edge += width;
		return start;
	});
}

describe('columns of tables with cell spacing against the grids Word saved', () => {
	// A first row with merged cells says nothing about each column.
	const plainFirstRow = named.filter(
		([, { body }]) => !/^.*?<\/w:tr>/s.exec(body)?.[0].includes('gridSpan'),
	);

	it.each(plainFirstRow)('%s', async (_name, entry) => {
		const { model, table, layout } = await layOutCase(entry);
		const spacing = tableCellSpacing(table, model.tableStyles)?.[0] ?? 0;
		const [row] = firstTableBox(layout).rows;
		const starts = row!.geometry!.map((cell) => (cell.xPx - (row!.frame?.xPx ?? 0)) * 15);
		const wanted = boxStarts(entry.grid, spacing);
		// An automatic table that fills the page is 3 twips narrower here than in Word.
		for (const [column, start] of starts.entries())
			expect(Math.abs(start - wanted[column]!), `column ${column}`).toBeLessThanOrEqual(3);
	});

	it('leaves each cell its box and the space around it', async () => {
		const { layout } = await layOutCase(cases['auto-a1-120']!);
		const [row] = firstTableBox(layout).rows;
		const boxes = row!.geometry!.map((cell) => Math.round(cell.widthPx * 15));
		expect(boxes.map((width, column) => width + spacingAdditions(3, 120)[column]!)).toEqual(
			cases['auto-a1-120']!.grid,
		);
	});
});

describe('tables with cell spacing drawn as in Word', () => {
	const drawn = [...named, ...Object.entries(edges)].filter(
		(entry): entry is [string, WordTableCase & Required<Pick<WordTableCase, 'pages'>>] =>
			entry[1].pages !== undefined,
	);

	/**
	 * Only the texts and fills of these are compared. Rows without spacing are drawn by their own
	 * painters, and Word cuts a line where a thick one crosses it.
	 */
	const OTHER_LINES = new Set([
		'rowonly1',
		'thick',
		'own-thick-second-row',
		'thick-vmerge',
		'thick-page-end',
		'right-plain-mode14',
		'plain-margins-mode14',
		'plain-mode14',
	]);

	it.each(drawn)('%s', async (name, entry) => {
		const { layout } = await layOutCase(entry);
		const pages = drawnPages(layout);
		expect(pages).toHaveLength(entry.pages.length);
		for (const [index, page] of entry.pages.entries()) {
			// Word sets the rest of a row that a page cuts one table border lower below repeated headers.
			if (name === 'thick-page-end' && index > 0) continue;
			const texts = page.texts.filter(([text]) => text !== 'before' && text !== 'after');
			let differences = pageDifferences({ ...page, texts }, pages[index]!, widestBorder(entry));
			if (OTHER_LINES.has(name))
				differences = differences.filter((line) => !line.startsWith('line'));
			expect(differences).toEqual([]);
		}
	});
});

describe('a spacing of 0, rows of different spacing and older floating tables as in Word', () => {
	it.each(mixed)('%s', async (name, entry) => {
		const { layout } = await layOutCase(entry);
		const pages = drawnPages(layout);
		expect(pages).toHaveLength(entry.pages.length);
		// The lines are kept for thin borders, and rows without spacing have their own painters.
		const withLines = /^mixL?\d+-\d+-\d+-b4$/.test(name);
		for (const [index, page] of entry.pages.entries()) {
			const texts = page.texts.filter(([text]) => !['before', 'after', 'f'].includes(text));
			const differences = pageDifferences(
				{ ...page, texts },
				pages[index]!,
				widestBorder(entry),
				0.5,
			);
			expect(differences.filter((line) => withLines || !line.startsWith('line'))).toEqual([]);
		}
	});

	it('draws a merge in one piece where the rows agree, with the height of all of it kept', async () => {
		const merge = async (name: string) => {
			const { rows } = firstTableBox((await layOutCase(Object.fromEntries(mixed)[name]!)).layout);
			return rows.map((row) => row.geometry![1]!);
		};
		const [first, second, third] = await merge('mix20-20-120-b4');
		expect(second!.box!.heightPx).toBe(0);
		expect(third!.box!.heightPx).toBeGreaterThan(0);
		expect(first!.borders!.bottom).toBeUndefined();
		expect(third!.borders!.top).toBeUndefined();
		expect(third!.borders!.bottom).toBeDefined();
		expect(first!.box!.mergedHeightPx).toBeCloseTo(first!.box!.heightPx + third!.box!.heightPx, 3);
		// Rows without spacing draw their part of the merge as a plain cell.
		const [spaced, ...plain] = await merge('mix60-None-None-b4');
		expect(spaced!.box!.mergedHeightPx).toBeGreaterThan(spaced!.box!.heightPx);
		expect(plain.map((cell) => cell.box)).toEqual([undefined, undefined]);
	});
});

describe('rows with cell spacing', () => {
	it('starts and ends every part of a table on two pages with the table borders', async () => {
		const { layout } = await layOutCase(cases.split!);
		const tables = layout.pages.map((page) =>
			page.columns[0]!.blocks.find((block) => block.kind === 'table'),
		);
		expect(tables).toHaveLength(2);
		for (const table of tables) {
			if (table?.kind !== 'table') throw new Error('expected a table on each page');
			expect(table.rows[0]!.frame!.borders.top).toBeDefined();
			expect(table.rows.at(-1)!.frame!.borders.bottom).toBeDefined();
			for (const row of table.rows.slice(0, -1)) expect(row.frame!.borders.bottom).toBeUndefined();
			// The header row is repeated.
			expect(table.rows[0]!.cells[0]![0]!.lines[0]!.fragments[0]!.text).toBe('h0');
		}
	});

	it('gives a vertically merged cell the gap between its rows', async () => {
		const { layout } = await layOutCase(cases.vmerge!);
		const [first, second] = firstTableBox(layout).rows;
		const merged = first!.geometry![0]!.box!;
		const beside = first!.geometry![1]!.box!;
		const below = second!.geometry!.at(-1)!.box!;
		expect(merged.topPx + merged.heightPx).toBeCloseTo(
			second!.yPx - first!.yPx + below.topPx + below.heightPx,
			3,
		);
		expect(merged.heightPx).toBeGreaterThan(beside.heightPx + below.heightPx);
	});

	it('gives rows of a table without cell spacing neither a frame nor boxes', async () => {
		const { layout } = await layOutCase(cases.plain!);
		for (const row of firstTableBox(layout).rows) {
			expect(row.frame).toBeUndefined();
			for (const cell of row.geometry!) expect(cell.box).toBeUndefined();
		}
	});

	it.each(['sty-nil', 'auto-ty-nil', 'auto-ty-pct'])('%s has no cell spacing', async (name) => {
		const { layout } = await layOutCase(cases[name]!);
		expect(firstTableBox(layout).rows[0]!.frame).toBeUndefined();
	});
});
