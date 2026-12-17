import { describe, expect, it } from 'vitest';
import { twips } from '../index';
import probe from '../__fixtures__/footnote-space-after/word-probe.json';
import { layoutSections } from './page-flow';
import type { LayoutColumns, LayoutParagraph } from './input';
import { footnoteTrailingPx, type LayoutPageBox, type LayoutResult } from './result';

// The probe's page (word-probe.json, see its README) in CSS pixels: 400 x 300 pt, 50 pt margins.
const PX = 4 / 3;
const page = {
	widthPx: 400 * PX,
	heightPx: 300 * PX,
	marginTopPx: 50 * PX,
	marginBottomPx: 50 * PX,
	marginLeftPx: 50 * PX,
	marginRightPx: 50 * PX,
};
// Lines exactly 10 pt high.
const measurer = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 10 * PX };

interface ProbeCase {
	widowControl: boolean;
	noteLines: number;
	lead: number;
	afterPt: number;
	bodyLinesPage1: number;
	notes: { line: number; page: number; bottomPt: number }[];
}

function blocks(probeCase: ProbeCase): LayoutParagraph[] {
	return Array.from({ length: 40 }, (_, index): LayoutParagraph => {
		const id = `L${index + 1}`;
		if (index + 1 !== probeCase.lead)
			return { kind: 'paragraph', id, widowControl: probeCase.widowControl, runs: [{ text: id }] };
		return {
			kind: 'paragraph',
			id,
			widowControl: probeCase.widowControl,
			runs: [{ text: id }, { text: '1', footnoteReferenceId: '1' }],
			footnotes: [
				{
					id: '1',
					paragraphs: [
						{
							kind: 'paragraph',
							id: 'note',
							widowControl: probeCase.widowControl,
							runs: [
								{
									text: Array.from(
										{ length: probeCase.noteLines },
										(_, line) => `N${line + 1}`,
									).join('\n'),
								},
							],
							spacingAfterTwips: twips(probeCase.afterPt * 20),
						},
					],
				},
			],
		};
	});
}

/** Every note line in order: its 1-based page and its bottom in points from the page top. */
function noteLines(result: LayoutResult) {
	return result.pages.flatMap((sheet: LayoutPageBox, index) => {
		const notes = sheet.footnotes ?? [];
		const height = sheet.footnoteHeightPx ?? notes.reduce((sum, note) => sum + note.heightPx, 0);
		const top = sheet.heightPx - sheet.marginBottomPx - footnoteTrailingPx(sheet) - height;
		return notes.flatMap((note) =>
			note.paragraphs.flatMap((paragraph) =>
				paragraph.lines.map((line) => ({
					page: index + 1,
					bottomPt: (top + note.yPx + paragraph.yPx + line.yPx + line.heightPx) / PX,
				})),
			),
		);
	});
}

/**
 * Without widow control Word keeps a reference line with only the first line of its note; ooxml
 * still asks for two note lines (#423) and moves the reference: a known gap in the parity checklist.
 */
const twoLineRule = (probeCase: ProbeCase) =>
	!probeCase.widowControl &&
	probeCase.notes.length > 1 &&
	probeCase.notes[0]!.page !== probeCase.notes.at(-1)!.page;

const areas: [string, LayoutColumns | undefined][] = [
	['the note area', undefined],
	['a native single note column', { count: 1, gapPx: 0 }],
];

function matchesWord(probeCase: ProbeCase, footnoteColumns: LayoutColumns | undefined): void {
	const result = layoutSections(
		{
			sections: [
				{ page, ...(footnoteColumns ? { footnoteColumns } : {}), blocks: blocks(probeCase) },
			],
		},
		measurer,
	);
	expect(result.pages[0]!.columns[0]!.blocks.length).toBe(probeCase.bodyLinesPage1);
	const lines = noteLines(result);
	expect(lines.map((line) => line.page)).toEqual(probeCase.notes.map((note) => note.page));
	// Word's glyph boxes end about 0.6 pt below the line.
	for (const [index, line] of lines.entries())
		expect(Math.abs(line.bottomPt - probeCase.notes[index]!.bottomPt)).toBeLessThan(1);
}

const label = (name: string, probeCase: ProbeCase) =>
	`${name}: widow control ${probeCase.widowControl}, ${probeCase.noteLines} note lines, ` +
	`reference on line ${probeCase.lead}, ${probeCase.afterPt} pt after`;

describe('space after the last footnote paragraph matches Word 16 (word-probe.json)', () => {
	const cases = probe.cases as ProbeCase[];
	for (const [name, footnoteColumns] of areas) {
		for (const probeCase of cases.filter((probeCase) => !twoLineRule(probeCase)))
			it(label(name, probeCase), () => matchesWord(probeCase, footnoteColumns));
		for (const probeCase of cases.filter(twoLineRule))
			it.fails(label(name, probeCase), () => matchesWord(probeCase, footnoteColumns));
	}
});
