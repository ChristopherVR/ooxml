import { describe, expect, it } from 'vitest';
import { createFakeMeasurer, layoutSections } from './index';
import type { LayoutBlock, LayoutDocumentInput, LayoutParagraph, LayoutTable } from './input';
import { NO_TWIPS, pxToTwips } from './units';

const measurer = createFakeMeasurer();

const PAGE = {
	widthPx: 500,
	heightPx: 500,
	marginTopPx: 50,
	marginBottomPx: 50,
	marginLeftPx: 50,
	marginRightPx: 50,
};
// Usable column height = 400 px. With exact line height 20 px, a page holds 20 lines.

function p(id: string, text: string, opts: Partial<LayoutParagraph> = {}): LayoutParagraph {
	return {
		kind: 'paragraph',
		id,
		lineSpacingTwips: pxToTwips(20),
		lineSpacingRule: 'exact',
		spacingBeforeTwips: NO_TWIPS,
		spacingAfterTwips: NO_TWIPS,
		widowControl: true,
		runs: [{ text, fontSizePt: 12 }],
		...opts,
	};
}

function pageParagraphIds(blocks: LayoutBlock[]): string[][] {
	const input: LayoutDocumentInput = { sections: [{ page: PAGE, blocks }] };
	const result = layoutSections(input, measurer);
	return result.pages.map((page) =>
		page.columns.flatMap((col) =>
			col.blocks.flatMap((b) =>
				b.kind === 'paragraph'
					? [`${b.blockId}:${b.lines.length}`]
					: b.rows.map((r) => `row:${r.cells[0]?.[0]?.blockId ?? ''}`),
			),
		),
	);
}

describe('keepNext pagination (#578, #579, #580, #600)', () => {
	it('#578: moves a keepNext chain longer than a page to the next page and fills it without an early break', () => {
		const blocks: LayoutBlock[] = [];
		// 18 plain paragraphs (page holds 20 lines)
		for (let i = 1; i <= 18; i++) blocks.push(p(`P${i}`, `P${i}`));
		// 25 keepNext paragraphs (chain = 26 lines > 20-line page)
		for (let i = 19; i <= 43; i++) blocks.push(p(`P${i}`, `P${i}`, { keepNext: true }));
		// 10 plain paragraphs
		for (let i = 44; i <= 53; i++) blocks.push(p(`P${i}`, `P${i}`));

		const pages = pageParagraphIds(blocks);
		expect(pages).toHaveLength(3);
		expect(pages[0]).toHaveLength(18);
		expect(pages[0]?.at(-1)).toBe('P18:1');
		expect(pages[1]).toHaveLength(20);
		expect(pages[1]?.[0]).toBe('P19:1');
		expect(pages[1]?.at(-1)).toBe('P38:1');
		expect(pages[2]?.[0]).toBe('P39:1');
	});

	it('#578: fills page 2 when an oversized keepNext chain starts with a page break', () => {
		const blocks: LayoutBlock[] = [];
		for (let i = 1; i <= 5; i++) blocks.push(p(`P${i}`, `P${i}`));
		blocks.push(
			p('P6', '', {
				keepNext: true,
				runs: [
					{ text: '', fontSizePt: 12, breakAfter: 'page' },
					{ text: 'P6', fontSizePt: 12 },
				],
			}),
		);
		for (let i = 7; i <= 30; i++) blocks.push(p(`P${i}`, `P${i}`, { keepNext: true }));
		for (let i = 31; i <= 35; i++) blocks.push(p(`P${i}`, `P${i}`));

		const pages = pageParagraphIds(blocks);
		expect(pages).toHaveLength(3);
		expect(pages[0]?.[0]).toBe('P1:1');
		expect(pages[1]).toHaveLength(20);
		expect(pages[1]?.[0]).toBe('P6:1');
		expect(pages[1]?.at(-1)).toBe('P25:1');
		expect(pages[2]?.[0]).toBe('P26:1');
	});

	it('#579: splits a multi-line keepNext paragraph without keepLines instead of moving it whole', () => {
		const fourLineText = Array.from({ length: 20 }, (_, i) => `word${i}`).join(' ');
		const blocks: LayoutBlock[] = [];
		// 10 one-line paragraphs -> 10 lines left on 20-line page
		for (let i = 1; i <= 10; i++) blocks.push(p(`P${i}`, `P${i}`));
		// Three 4-line keepNext paragraphs (no keepLines): P11 (4), P12 (4), P13 (4)
		for (let i = 11; i <= 13; i++) blocks.push(p(`P${i}`, fourLineText, { keepNext: true }));
		blocks.push(p('P14', 'P14'));

		const pages = pageParagraphIds(blocks);
		expect(pages).toHaveLength(2);
		// P1..P10 (10) + P11 (4) + P12 (4) + first 2 lines of P13 (2) = 20 lines on page 1
		expect(pages[0]?.at(-1)).toBe('P13:2');
		// Last 2 lines of P13 + P14 on page 2
		expect(pages[1]?.[0]).toBe('P13:2');
		expect(pages[1]?.[1]).toBe('P14:1');
	});

	it('#580: does not insert a blank page when a keepNext paragraph starts with a page break', () => {
		const blocks: LayoutBlock[] = [];
		for (let i = 1; i <= 5; i++) blocks.push(p(`P${i}`, `P${i}`));
		blocks.push(
			p('P6', '', {
				keepNext: true,
				runs: [
					{ text: '', fontSizePt: 12, breakAfter: 'page' },
					{ text: 'P6', fontSizePt: 12 },
				],
			}),
		);
		// Chain of 18 lines fits on a 20-line page, but not in the 15 lines left on page 1
		for (let i = 7; i <= 22; i++) blocks.push(p(`P${i}`, `P${i}`, { keepNext: true }));
		blocks.push(p('P23', 'P23'));

		const pages = pageParagraphIds(blocks);
		expect(pages).toHaveLength(2);
		expect(pages[1]?.[0]).toBe('P6:1');
		expect(pages[1]?.at(-1)).toBe('P23:1');
	});

	it('uses the current page boundary for a leading break that does not fit', () => {
		const table: LayoutTable = {
			kind: 'table',
			id: 'table',
			rows: [{ heightPx: 390, heightRule: 'exact', cells: [{ paragraphs: [p('row', 'A')] }] }],
		};
		const marker = { text: '', fontSizePt: 12, breakAfter: 'page' } as const;
		const next = { text: 'Text on the next page', fontSizePt: 12 };
		const leading = p('text', '', { runs: [marker, next] });
		const standalone = p('break', '', { runs: [marker] });
		const spaced = p('text', '', { runs: [{ ...marker, text: ' ' }, next] });
		const twoBreaks = p('text', '', { runs: [marker, marker, next] });
		expect(pageParagraphIds([table, leading])).toEqual([['row:row', 'text:1'], ['text:1']]);
		expect(pageParagraphIds([table, standalone, p('text', next.text)])).toHaveLength(3);
		expect(pageParagraphIds([table, spaced])).toHaveLength(3);
		expect(pageParagraphIds([table, twoBreaks])).toHaveLength(3);
	});

	it('moves a break in a paragraph of its own past a full text page, leaving a blank page', () => {
		// Word 16, modes 12, 14 and 15: the line of the break does not fit under the text, so
		// the break opens the next page and the following paragraph starts on the one after.
		const filler = Array.from({ length: 20 }, (_, i) => p(`F${i + 1}`, `Line ${i + 1}`));
		const marker = { text: '', fontSizePt: 12, breakAfter: 'page' } as const;
		const next = { text: 'Text on the next page', fontSizePt: 12 };
		const pages = pageParagraphIds([
			...filler,
			p('break', '', { runs: [marker] }),
			p('next', next.text),
		]);
		expect(pages.map((page) => page.at(-1))).toEqual(['F20:1', 'break:1', 'next:1']);
		// A break followed by text in the same paragraph is still consumed at the page end.
		const leading = p('text', '', { runs: [marker, next] });
		expect(pageParagraphIds([...filler, leading])).toHaveLength(2);
	});

	it('leaves a blank page for a break-only paragraph under a full text page that follows a table', () => {
		// Word 16, mode 15: a table filling page 1, lines on page 2, then a break-only paragraph.
		// When the break line fits under the lines, the text after it starts page 3; when the lines
		// fill page 2, the break takes page 3 and the text starts page 4 (#843 keeps a table row
		// from growing past Word's height, which made the break line miss page 2 in b2068cc6).
		const table: LayoutTable = {
			kind: 'table',
			id: 'table',
			rows: [{ heightPx: 390, heightRule: 'exact', cells: [{ paragraphs: [p('row', 'A')] }] }],
		};
		const marker = { text: '', fontSizePt: 12, breakAfter: 'page' } as const;
		const sequence = (lines: number) => [
			table,
			...Array.from({ length: lines }, (_, i) => p(`L${i + 1}`, `Line ${i + 1}`)),
			p('break', '', { runs: [marker] }),
			p('next', 'Text after the break'),
		];
		expect(pageParagraphIds(sequence(19)).map((page) => page.at(-1))).toEqual([
			'row:row',
			'break:1',
			'next:1',
		]);
		expect(pageParagraphIds(sequence(20)).map((page) => page.at(-1))).toEqual([
			'row:row',
			'L20:1',
			'break:1',
			'next:1',
		]);
	});

	it('#600: respects w:keepNext on paragraphs inside table rows', () => {
		const makeTable = (keepRows: number[]): LayoutTable => ({
			kind: 'table',
			id: 'T1',
			widthPx: 300,
			rows: Array.from({ length: 6 }, (_, i) => ({
				heightPx: 20,
				heightRule: 'exact',
				cells: [
					{
						widthPx: 300,
						paragraphs: [p(`R${i + 1}`, `Row ${i + 1}`, { keepNext: keepRows.includes(i) })],
					},
				],
			})),
		});

		// 14 paragraphs (280 px) + 6-row table (120 px) = 400 px (fits on page 1), P15 does not.
		const allRows = pageParagraphIds([
			...Array.from({ length: 14 }, (_, i) => p(`P${i + 1}`, `P${i + 1}`)),
			makeTable([0, 1, 2, 3, 4, 5]),
			p('P15', 'P15'),
		]);
		expect(allRows).toHaveLength(2);
		expect(allRows[0]).toHaveLength(14);
		expect(allRows[1]?.[0]).toBe('row:R1');
		expect(allRows[1]?.at(-1)).toBe('P15:1');

		// Last row only: rows 1-5 stay on page 1, row 6 moves with P15 to page 2.
		const lastRow = pageParagraphIds([
			...Array.from({ length: 14 }, (_, i) => p(`P${i + 1}`, `P${i + 1}`)),
			makeTable([5]),
			p('P15', 'P15'),
		]);
		expect(lastRow).toHaveLength(2);
		expect(lastRow[0]?.at(-1)).toBe('row:R5');
		expect(lastRow[1]?.[0]).toBe('row:R6');
		expect(lastRow[1]?.[1]).toBe('P15:1');

		// Rows 1-5 with keepNext when only 3 rows fit on page 1: whole table moves to page 2.
		const acrossPage = pageParagraphIds([
			...Array.from({ length: 17 }, (_, i) => p(`P${i + 1}`, `P${i + 1}`)),
			makeTable([0, 1, 2, 3, 4]),
			p('P18', 'P18'),
		]);
		expect(acrossPage).toHaveLength(2);
		expect(acrossPage[0]).toHaveLength(17);
		expect(acrossPage[1]?.[0]).toBe('row:R1');
	});

	it('starts an oversized row chain below the heading that is kept with the table', () => {
		const rows = Array.from({ length: 25 }, (_, index) => ({
			heightPx: 20,
			heightRule: 'exact' as const,
			cells: [{ widthPx: 300, paragraphs: [p(`R${index + 1}`, 'Row', { keepNext: true })] }],
		}));
		const pages = pageParagraphIds([
			p('heading', 'Heading', { keepNext: true }),
			{ kind: 'table', id: 'table', widthPx: 300, rows },
			p('after', 'After'),
		]);

		expect(pages).toHaveLength(2);
		expect(pages[0]?.slice(0, 2)).toEqual(['heading:1', 'row:R1']);
		expect(pages[1]?.slice(-2)).toEqual(['row:R25', 'after:1']);
	});

	it('keeps a header with the start of a splittable body row', () => {
		const table: LayoutTable = {
			kind: 'table',
			id: 'table',
			widthPx: 300,
			rows: [
				{
					isHeader: true,
					cells: [{ paragraphs: [p('header', 'Header', { keepNext: true })] }],
				},
				{ cells: [{ paragraphs: [p('body', 'one\ntwo\nthree\nfour\nfive\nsix')] }] },
			],
		};
		const before = Array.from({ length: 16 }, (_, index) => p(`pre${index}`, 'Before'));
		const pages = pageParagraphIds([...before, table]);

		expect(pages).toHaveLength(2);
		expect(pages[0]?.slice(-2)).toEqual(['row:header', 'row:body']);
		expect(pages[1]).toEqual(['row:header', 'row:body']);
	});
});
