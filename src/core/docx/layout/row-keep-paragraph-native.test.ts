import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutParagraph, LayoutTable } from './input';
import type { TextMeasurer } from './measure';
import { tableKeepNext } from './table-keep-next';

// Word 16 (scripts/office/word/record-word-row-keep-paragraph.ps1): 20 pt lines, 40 to a page,
// a two-column table whose first cell holds one-line paragraphs, some with keepNext. A row moves on
// with what follows (the next row or paragraph) only when the first paragraph of its first cell
// has keepNext, split or not and in modes 14 and 15; the property on a later paragraph, the last
// one included, or in the second cell links nothing. A run of such rows moves on together.
interface NativeRow {
	lines: number;
	keep: number[];
	cantSplit: boolean;
	otherKeep: boolean;
}
const evidence = JSON.parse(
	readFileSync(
		new URL('../__fixtures__/row-keep-paragraph/word-row-keep-paragraph.json', import.meta.url),
		'utf8',
	),
) as {
	cases: {
		name: string;
		mode: number;
		filler: number;
		rows: NativeRow[];
		pages: Record<string, number>;
	}[];
};

const measurer: TextMeasurer = { widthOf: (text) => text.length * 5, lineHeightOf: () => 20 };
const page = {
	widthPx: 600,
	heightPx: 1000,
	marginTopPx: 100,
	marginRightPx: 100,
	marginBottomPx: 100,
	marginLeftPx: 100,
};
const paragraph = (id: string, keepNext = false): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text: id }],
	widowControl: false,
	...(keepNext ? { keepNext: true } : {}),
});
const table = (rows: NativeRow[], legacy: boolean): LayoutTable => ({
	kind: 'table',
	id: 't',
	widthPx: 400,
	...(legacy ? { rowSplitIgnoresParagraphKeeps: true as const } : {}),
	rows: rows.map((row, index) => ({
		...(row.cantSplit ? { cantSplit: true } : {}),
		cells: [
			{
				widthPx: 200,
				paragraphs: Array.from({ length: row.lines }, (_, line) =>
					paragraph(`r${index + 1}c${line}`, row.keep.includes(line)),
				),
			},
			{ widthPx: 200, xPx: 200, paragraphs: [paragraph(`d${index + 1}`, row.otherKeep)] },
		],
	})),
});

describe('the paragraph that links a table row to what follows (Word 16)', () => {
	it.each(evidence.cases.map((native) => [native.name, native] as const))('%s', (_, native) => {
		const filler = Array.from({ length: native.filler }, (_, index) => paragraph(`f${index + 1}`));
		const { pages } = layoutDocument(
			{
				sections: [
					{ page, blocks: [...filler, table(native.rows, native.mode < 15), paragraph('after')] },
				],
			},
			measurer,
		);
		const pageOf = (id: string) =>
			pages.findIndex((laid) =>
				laid.columns.some((column) =>
					column.blocks.some(
						(block) =>
							block.blockId === id ||
							(block.kind === 'table' &&
								block.rows.some((row) =>
									row.cells.some((cell) => cell.some((box) => box.blockId === id)),
								)),
					),
				),
			) + 1;
		expect(Object.fromEntries(Object.keys(native.pages).map((id) => [id, pageOf(id)]))).toEqual(
			native.pages,
		);
	});
});

describe('tableKeepNext', () => {
	const row = (keep: number[], rowSpan?: number) => ({
		cells: [
			{
				widthPx: 200,
				...(rowSpan ? { rowSpan, verticalMerge: 'restart' as const } : {}),
				paragraphs: [0, 1, 2].map((index) => paragraph(`c${index}`, keep.includes(index))),
			},
		],
	});
	it.each([
		[[0], true],
		[[0, 2], true],
		[[1], false],
		[[2], false],
		[[1, 2], false],
	] as const)('links the row through its first paragraph only (keep %j)', (keep, linked) => {
		const result = tableKeepNext(row([...keep]));
		expect(result?.wholeRow ?? false).toBe(linked);
		expect(result?.trailsRow ?? false).toBe(linked);
	});
	it('links nothing when the rows are released', () => {
		const result = tableKeepNext(row([0, 1, 2]), false);
		expect(result?.wholeRow).toBe(false);
		expect(result?.trailsRow).toBe(false);
	});
	it('keeps a merged first cell whole only when all its paragraphs chain', () => {
		expect(tableKeepNext(row([0], 2))?.wholeRow).toBe(false);
		expect(tableKeepNext(row([0], 2))?.trailsRow).toBe(true);
		expect(tableKeepNext(row([0, 1, 2], 2))?.wholeRow).toBe(true);
		expect(tableKeepNext(row([0, 1, 2], 2), true, false)?.wholeRow).toBe(false);
	});
});
