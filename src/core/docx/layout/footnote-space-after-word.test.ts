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

function blocks(
	probeCase: Pick<ProbeCase, 'lead' | 'afterPt' | 'noteLines' | 'widowControl'>,
): LayoutParagraph[] {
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
		for (const probeCase of cases)
			it(label(name, probeCase), () => matchesWord(probeCase, footnoteColumns));
	}
});

// Word 16.0.20625, modes 14 and 15. In the same probe, use Tables.Add on the
// footnote range with three 10 pt exact rows. Word leaves a paragraph on each side.
it.each([
	[17, 1],
	[18, 0],
])(
	'keeps the opening note paragraph with the reference on line %i before a table',
	(lead, rows) => {
		const items = blocks({ lead, afterPt: 0, noteLines: 1, widowControl: true });
		const note = items[lead - 1]!.footnotes![0]!;
		const last: LayoutParagraph = { kind: 'paragraph', id: 'end', runs: [{ text: '' }] };
		note.paragraphs.push(last);
		note.blocks = [
			note.paragraphs[0]!,
			{
				kind: 'table',
				id: 'table',
				rows: ['a', 'b', 'c'].map((id) => ({
					heightRule: 'exact',
					heightPx: 10 * PX,
					cells: [{ paragraphs: [{ kind: 'paragraph', id, runs: [{ text: id }] }] }],
				})),
			},
			last,
		];
		const { pages } = layoutSections({ sections: [{ page, blocks: items }] }, measurer);
		expect(pages[0]!.columns[0]!.blocks).toHaveLength(lead);
		expect(pages[0]!.footnotes?.[0]?.paragraphs[0]?.blockId).toBe('note');
		const rowCounts = pages.map(
			(sheet) =>
				(sheet.footnotes ?? []).flatMap((entry) =>
					(entry.blocks ?? []).flatMap((block) => (block.kind === 'table' ? block.rows : [])),
				).length,
		);
		expect(rowCounts.slice(0, 2)).toEqual([rows, 3 - rows]);
	},
);
