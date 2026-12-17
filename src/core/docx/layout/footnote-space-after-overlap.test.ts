import { describe, expect, it } from 'vitest';
import { twips } from '../index';
import { layoutSections } from './page-flow';
import type { LayoutColumns, LayoutParagraph } from './input';
import { footnoteTrailingPx, type LayoutPageBox } from './result';

// A 200px-tall page with a 40px bottom margin (the footer sits below it), 20px lines.
const page = {
	widthPx: 200,
	heightPx: 200,
	marginTopPx: 0,
	marginBottomPx: 40,
	marginLeftPx: 0,
	marginRightPx: 0,
};
const measurer = { widthOf: (text: string) => text.length * 10, lineHeightOf: () => 20 };
const SEPARATOR_PX = 12;

/** A body line carrying a note reference; its note has `noteLines` lines and `afterPt` space after. */
function reference(id: string, noteLines: number, afterPt: number): LayoutParagraph {
	return {
		kind: 'paragraph',
		id,
		runs: [{ text: 'R' }, { text: '1', footnoteReferenceId: id }],
		footnotes: [
			{
				id,
				paragraphs: [
					{
						kind: 'paragraph',
						id: `${id}-note`,
						widowControl: false,
						runs: [{ text: Array.from({ length: noteLines }, () => 'N').join('\n') }],
						spacingAfterTwips: twips(afterPt * 20),
					},
				],
			},
		],
	};
}
const body = (id: string, count: number): LayoutParagraph => ({
	kind: 'paragraph',
	id,
	widowControl: false,
	runs: [{ text: Array.from({ length: count }, (_, index) => `L${index}`).join('\n') }],
});

/** The note area's top and bottom, as the renderers place it above the bottom margin. */
function noteArea(sheet: LayoutPageBox) {
	const notes = sheet.footnotes ?? [];
	const heightPx = sheet.footnoteHeightPx ?? notes.reduce((sum, note) => sum + note.heightPx, 0);
	const bottom = sheet.heightPx - sheet.marginBottomPx - footnoteTrailingPx(sheet);
	const top = bottom - heightPx;
	const separator = sheet.footnoteSeparator?.heightPx ?? SEPARATOR_PX;
	const notesBottom = Math.max(0, ...notes.map((note) => note.yPx + note.heightPx));
	return { top, bottom, separatorTop: top - separator, notesBottom: top + notesBottom };
}

function bodyBottom(sheet: LayoutPageBox): number {
	return Math.max(
		0,
		...sheet.columns.flatMap((column) =>
			column.blocks.flatMap((block) =>
				block.kind === 'paragraph'
					? block.lines.map((line) => sheet.marginTopPx + block.yPx + line.yPx + line.heightPx)
					: [sheet.marginTopPx + block.yPx + block.heightPx],
			),
		),
	);
}

const areas: [string, LayoutColumns | undefined][] = [
	['the legacy note area', undefined],
	['the modern single note column', { count: 1, gapPx: 0 }],
	['two balanced note columns', { count: 2, gapPx: 10 }],
];

// A reference low on the page gets less room than its whole note with its space after: the note
// must then lose that space (or split), never run into the body above or the footer below.
describe('space after the last footnote paragraph never overlaps body or footer', () => {
	for (const [name, footnoteColumns] of areas)
		for (const afterPt of [0, 8, 20])
			for (const lead of [0, 3, 4, 5])
				it(`${name}, ${afterPt} pt after, reference after ${lead} body lines`, () => {
					const result = layoutSections(
						{
							sections: [
								{
									page,
									...(footnoteColumns ? { footnoteColumns } : {}),
									blocks: [
										...(lead ? [body('lead', lead)] : []),
										reference('1', 2, afterPt),
										body('body', 6),
									],
								},
							],
						},
						measurer,
					);
					for (const sheet of result.pages) {
						if (!sheet.footnotes?.length) continue;
						const area = noteArea(sheet);
						// The notes and their kept space after stay inside the area, above the footer.
						expect(area.notesBottom).toBeLessThanOrEqual(area.bottom + 1e-6);
						for (const note of sheet.footnotes)
							expect(note.yPx + note.heightPx).toBeLessThanOrEqual(area.bottom - area.top + 1e-6);
						// The body ends above the separator.
						expect(bodyBottom(sheet)).toBeLessThanOrEqual(area.separatorTop + 1e-6);
					}
				});
});
