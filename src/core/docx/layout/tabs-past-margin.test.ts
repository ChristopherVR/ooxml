import { describe, expect, it } from 'vitest';
import { layoutParagraph } from './paragraph-layout';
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
