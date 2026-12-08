import { describe, expect, it } from 'vitest';
import { sectionsOf, type DocumentModel } from '../index';
import { twips } from '../units';
import { adaptDocumentModel } from './adapter';
import { layoutDocumentModel } from './layout';
import { layoutParagraph } from './paragraph-layout';
import { goesToCustomStop } from './tab-stops';
import type { LayoutParagraph } from './input';
import type { TextMeasurer } from './measure';

// Word 16 in compatibility mode 14: after a right tab that ends at the margin, a tab whose next
// stop is past the margin stays on the line, and the text after it runs on past the margin (Word
// draws what starts before the page edge). Mode 15 moves that tab to the next line.

const measurer: TextMeasurer = { widthOf: (text) => text.length * 8, lineHeightOf: () => 18 };

const paragraph = (text: string, legacy: boolean): LayoutParagraph => ({
	kind: 'paragraph',
	id: 'p',
	runs: [{ text, fontFamily: 'Calibri', fontSizePt: 11 }],
	tabStops: [{ posPx: 400, align: 'right' }],
	defaultTabStopPx: 48,
	...(legacy ? { tabsPastMarginStayOnLine: true as const, pageEdgeRoomPx: 96 } : {}),
});

const longLine = (
	after: string,
	tabStops: NonNullable<LayoutParagraph['tabStops']>,
): LayoutParagraph => ({
	...paragraph('', true),
	runs: [{ text: 'x'.repeat(49) + after, fontFamily: 'Calibri', fontSizePt: 11 }],
	tabStops,
});

const texts = (line: { fragments: { text: string; xPx: number }[] }) =>
	line.fragments.filter((f) => f.text.trim()).map((f) => [f.text, f.xPx]);

describe('a tab past the right margin in compatibility mode 14', () => {
	it('stays on the line and the rest of the line is not wrapped', () => {
		const { lines } = layoutParagraph(
			paragraph('Left\tRight\tAfter the margin words that go on', true),
			400,
			measurer,
			() => {},
		);
		expect(lines).toHaveLength(1);
		expect(lines[0]!.pastMargin).toBe(true);
		// The next default stop after 400 px is 432 px.
		expect(texts(lines[0]!)).toContainEqual(['After', 432]);
	});

	it('ends at a line break, as in Word', () => {
		const { lines } = layoutParagraph(
			paragraph('Left\tRight\tAfter\nNext line', true),
			400,
			measurer,
			() => {},
		);
		expect(lines).toHaveLength(2);
		expect(lines[1]!.pastMargin).toBeUndefined();
	});

	it('goes to the next line when text alone brings it to a default stop past the margin', () => {
		const { lines } = layoutParagraph(longLine('	After', []), 400, measurer, () => {});
		expect(lines).toHaveLength(2);
		expect(lines.every((line) => !line.pastMargin)).toBe(true);
	});

	it('goes to the next line after a left tab, as in Word', () => {
		const { lines } = layoutParagraph(
			{
				...paragraph('', true),
				runs: [{ text: `Left	${'x'.repeat(44)}	After`, fontFamily: 'Calibri', fontSizePt: 11 }],
				tabStops: [{ posPx: 40, align: 'left' }],
			},
			400,
			measurer,
			() => {},
		);
		expect(lines).toHaveLength(2);
		expect(lines.every((line) => !line.pastMargin)).toBe(true);
	});

	it('stays on the line for a custom stop past the margin', () => {
		const { lines } = layoutParagraph(
			longLine('	After words', [{ posPx: 420, align: 'left' }]),
			400,
			measurer,
			() => {},
		);
		expect(lines).toHaveLength(1);
		expect(texts(lines[0]!)).toContainEqual(['After', 420]);
	});

	it('goes to the next line when the first word after the tab would pass the page edge', () => {
		const { lines } = layoutParagraph(
			{ ...paragraph('Left	Right	After the margin', true), pageEdgeRoomPx: 60 },
			400,
			measurer,
			() => {},
		);
		expect(lines.length).toBeGreaterThan(1);
		expect(lines.every((line) => !line.pastMargin)).toBe(true);
	});

	it('keeps the text after a left tab that ends at the right limit on the line', () => {
		// Word 16, mode 14, body and table cell: `(c)`, a tab to a dot-leader stop at the right limit
		// and dots that end before the page edge stay on one line; a stop 15 pt inside the limit
		// moves the tab and the dots to the next line, and so does mode 15.
		const atStop = (posPx: number, legacy: boolean) =>
			layoutParagraph(
				{
					...paragraph('(c) some words	........', legacy),
					tabStops: [{ posPx, align: 'left', leader: 'dot' }],
				},
				400,
				measurer,
				() => {},
			).lines;
		expect(atStop(400, true)).toHaveLength(1);
		expect(atStop(400, true)[0]!.pastMargin).toBe(true);
		expect(atStop(380, true).length).toBeGreaterThan(1);
		expect(atStop(400, false).length).toBeGreaterThan(1);
	});

	it('keeps a long word after such a tab on the line in a table cell, which has no page edge', () => {
		// Word 16, mode 14: 70 capitals after a tab to the cell's right limit stay on the line.
		const { pageEdgeRoomPx: _room, ...body } = paragraph(`Text	${'W'.repeat(70)}`, true);
		const cell = (pageEdgeRoomPx?: number) =>
			layoutParagraph(
				{
					...body,
					tabStops: [{ posPx: 400, align: 'left' }],
					...(pageEdgeRoomPx === undefined ? { inTableCell: true as const } : { pageEdgeRoomPx }),
				},
				400,
				measurer,
				() => {},
			).lines;
		expect(cell()).toHaveLength(1);
		expect(cell(96).length).toBeGreaterThan(1);
	});

	it('keeps a word after spaces at the right limit without crossing the body page edge', () => {
		// Native Word 16: a mode-14 right-limit leader keeps the next word on the same
		// line even with a space after the tab, both in body text and in a table cell.
		const { pageEdgeRoomPx: _room, ...base } = paragraph('Prefix\t Next', true);
		const withTab = {
			...base,
			tabStops: [{ posPx: 400, align: 'left' as const, leader: 'dot' as const }],
		};
		const lines = (p: LayoutParagraph) => layoutParagraph(p, 400, measurer, () => {}).lines;
		expect(lines({ ...withTab, pageEdgeRoomPx: 96 })).toHaveLength(1);
		expect(lines({ ...withTab, inTableCell: true })).toHaveLength(1);
		// There is only enough page room for the word without the intervening space.
		expect(lines({ ...withTab, pageEdgeRoomPx: 32 }).length).toBeGreaterThan(1);
		const beforeBreak = {
			...withTab,
			runs: [{ text: 'Prefix\t \nNext', fontFamily: 'Calibri', fontSizePt: 11 }],
		};
		expect(lines({ ...beforeBreak, pageEdgeRoomPx: 96 })[0]?.pastMargin).toBeUndefined();
	});

	it('goes to the next line in compatibility mode 15', () => {
		const { lines } = layoutParagraph(
			paragraph('Left\tRight\tAfter the margin', false),
			400,
			measurer,
			() => {},
		);
		expect(lines.length).toBeGreaterThan(1);
		expect(lines.every((line) => !line.pastMargin)).toBe(true);
	});
});

describe('which tab stop a tab past the margin goes to', () => {
	it('counts custom stops of every alignment, not default or hanging ones', () => {
		for (const align of ['left', 'right', 'center', 'decimal'] as const)
			expect(goesToCustomStop(392, [{ posPx: 420, align }], undefined)).toBe(true);
		expect(goesToCustomStop(392, [], undefined)).toBe(false);
		expect(goesToCustomStop(392, [{ posPx: 420, align: 'bar' }], undefined)).toBe(false);
		expect(goesToCustomStop(392, [{ posPx: 300, align: 'right' }], undefined)).toBe(false);
		expect(goesToCustomStop(392, [{ posPx: 420, align: 'center' }], 400)).toBe(false);
	});
});

// 600 x 800 px page with 72 px margins: a 456 px text area. The right tab ends `Right` at the
// margin and the next tab goes to a default stop past it.
const row = 'Left	Right	After';
const documentModel = (extra: Partial<DocumentModel> = {}): DocumentModel => {
	const model: DocumentModel = {
		page: {
			width: 600,
			height: 800,
			marginTop: 72,
			marginRight: 72,
			marginBottom: 72,
			marginLeft: 72,
		},
		blocks: [
			{
				type: 'paragraph',
				id: 'p',
				tabStops: [{ posTwips: twips(456 * 15), align: 'right' }],
				runs: [{ text: row }],
			},
		],
		warnings: [],
		...extra,
	};
	return model;
};
const firstParagraph = (model: DocumentModel) => {
	const block = adaptDocumentModel(model).sections[0]!.blocks[0]!;
	if (block.kind !== 'paragraph') throw new Error('Expected a paragraph');
	return block;
};
const withSection = (
	model: DocumentModel,
	change: Partial<ReturnType<typeof sectionsOf>[number]>,
): DocumentModel => ({ ...model, sections: [{ ...sectionsOf(model)[0]!, ...change }] });
const pastMarginLines = (model: DocumentModel) =>
	layoutDocumentModel(model, measurer).pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				block.kind === 'paragraph' ? block.lines.filter((line) => line.pastMargin) : [],
			),
		),
	);

describe('the document adapter and tabs past the margin', () => {
	it('gives the room to the page edge in compatibility mode 14 only', () => {
		const legacy = firstParagraph(withSection(documentModel({ compatibilityMode: 14 }), {}));
		expect(legacy.tabsPastMarginStayOnLine).toBe(true);
		expect(legacy.pageEdgeRoomPx).toBeCloseTo(72, 6);
		expect(pastMarginLines(documentModel({ compatibilityMode: 14 }))).toHaveLength(1);
		const modern = firstParagraph(withSection(documentModel({ compatibilityMode: 15 }), {}));
		expect(modern.tabsPastMarginStayOnLine).toBeUndefined();
		expect(modern.pageEdgeRoomPx).toBeUndefined();
		expect(pastMarginLines(documentModel({ compatibilityMode: 15 }))).toEqual([]);
		expect(
			firstParagraph(documentModel({ compatibilityMode: 15 })).tabsPastMarginStayOnLine,
		).toBeUndefined();
	});

	it('counts a right-hand gutter in the room', () => {
		const model = withSection(documentModel({ compatibilityMode: 14 }), {
			rtlGutter: true,
			gutterTwips: twips(720),
		});
		expect(firstParagraph(model).pageEdgeRoomPx).toBeCloseTo(72 + 48, 6);
	});

	it('moves the tab to the next line in a column that does not end at the page margin', () => {
		const model = withSection(documentModel({ compatibilityMode: 14 }), {
			columns: { count: 2, spacingTwips: twips(720), equalWidth: true },
		});
		expect(firstParagraph(model).pageEdgeRoomPx).toBeUndefined();
		expect(pastMarginLines(model)).toEqual([]);
	});
});
