import { describe, expect, it } from 'vitest';
import { layoutDocument } from './layout';
import type { LayoutParagraph, LayoutTable } from './input';
import type { TextMeasurer } from './measure';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const page = {
	widthPx: 800,
	heightPx: 1000,
	marginTopPx: 100,
	marginRightPx: 100,
	marginBottomPx: 100,
	marginLeftPx: 100,
};
const paragraph = (id: string, text: string, keepNext = false): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	runs: [{ text }],
	...(keepNext && { keepNext: true }),
});
// M-130 p. 2: a floating table wider than the text column (laid out in the flow), every cell
// paragraph keepNext, 16 px below its paragraph; four rows of three lines.
const table: LayoutTable = {
	kind: 'table',
	id: 't',
	widthPx: 620,
	floating: {
		relativeFromH: 'margin',
		offsetXPx: 0,
		relativeFromV: 'paragraph',
		offsetYPx: 16,
		distance: { topPx: 0, rightPx: 10, bottomPx: 0, leftPx: 10 },
	},
	rows: Array.from({ length: 4 }, (_, index) => ({
		cells: [{ paragraphs: [paragraph(`c${index}`, 'word '.repeat(30), true)], widthPx: 620 }],
	})),
};

describe('a floating table laid out in the flow', () => {
	it('splits at the page bottom despite the keeps of its paragraphs', () => {
		// Word ends the table where the page ends and carries its last row to the next
		// (R-flottant-garder-suivant K2, M-130).
		const filler = Array.from({ length: 30 }, (_, index) => paragraph(`f${index}`, 'line'));
		const { pages } = layoutDocument(
			{ sections: [{ page, blocks: [...filler, table, paragraph('after', 'after')] }] },
			measurer,
		);
		const first = pages[0]!.columns[0]!.blocks.find((block) => block.blockId === 't');
		expect(first?.kind === 'table' && first.rows.length).toBe(3);
		const rest = pages[1]!.columns[0]!.blocks.find((block) => block.blockId === 't');
		expect(rest?.kind === 'table' && rest.rows.length).toBe(1);
	});
	it('splits a narrow floating table despite the keeps of its paragraphs', () => {
		// R-flottant-garder-suivant K3: half the text width, positioned beside the text.
		const narrow: LayoutTable = {
			...table,
			widthPx: 300,
			rows: table.rows.map((row) => ({
				...row,
				cells: row.cells.map((cell) => ({ ...cell, widthPx: 300 })),
			})),
		};
		const filler = Array.from({ length: 27 }, (_, index) => paragraph(`f${index}`, 'line'));
		const { pages } = layoutDocument(
			{ sections: [{ page, blocks: [...filler, narrow, paragraph('after', 'after')] }] },
			measurer,
		);
		const first = pages[0]!.columns[0]!.blocks.find((block) => block.blockId === 't');
		const rest = pages[1]?.columns[0]!.blocks.find((block) => block.blockId === 't');
		expect(first?.kind === 'table' && first.rows.length).toBeGreaterThan(0);
		expect(rest?.kind === 'table' && rest.rows.length).toBeGreaterThan(0);
	});
});
