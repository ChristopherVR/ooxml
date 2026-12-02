import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { simplePdf } from '../../pdf/test-support/build';
import { convertPdf, importPdf } from './index';

const text = (x: number, y: number, words: string, size = 11) =>
	`BT /F1 ${size} Tf ${x} ${y} Td (${words}) Tj ET `;

describe('PDF import highlights, paragraph borders and numbered clauses (#574, #575, #576)', () => {
	it('turns filled rectangles behind text runs into w:highlight / w:shd instead of page-anchored shapes (#574)', async () => {
		// One paragraph with two highlighted/shaded runs: yellow (#FFFF00) and light blue (#BDD7EE).
		// In simplePdf (612 x 792), y is bottom-up. Baseline at y = 700, rect height 14 from 696 to 710.
		const ops = [
			'1 1 0 rg 140 696 65 14 re f ', // yellow highlight behind "important"
			'0.741 0.843 0.933 rg 260 696 90 14 re f ', // #BDD7EE shading behind "supporting notes"
			'0 0 0 rg ',
			text(72, 700, 'Read the '),
			text(140, 700, 'important'),
			text(206, 700, ' and the '),
			text(260, 700, 'supporting notes'),
			text(352, 700, ' carefully.'),
		].join('');

		const { docx, report } = await convertPdf(simplePdf(ops));
		const xml = await (await JSZip.loadAsync(docx)).file('word/document.xml')!.async('string');

		// No page-anchored drawings left behind.
		expect(xml).not.toContain('<wp:anchor');
		expect(report.pages[0]!.notes.some((n) => n.includes('Vector drawings'))).toBe(false);

		// Yellow highlight and light-blue shading are attached directly to their runs.
		expect(xml).toContain('<w:highlight w:val="yellow"/>');
		expect(xml).toMatch(/<w:shd w:val="clear" w:color="auto" w:fill="BDD7EE"\/>/i);
	});

	it('turns a 4-sided frame around one paragraph into w:pBdr instead of a page-anchored drawing (#575)', async () => {
		// Three paragraphs: before, boxed, after.
		// Box frame drawn as 4 thin 1 pt lines around the middle paragraph (y=650).
		const ops = [
			text(72, 710, 'Paragraph before the boxed one.'),
			// 4 sides of a 1 pt box around x=[68..540], y=[644..664]
			'0 0 0 RG 1 w 68 664 m 540 664 l S ',
			'68 644 m 540 644 l S ',
			'68 644 m 68 664 l S ',
			'540 644 m 540 664 l S ',
			text(72, 650, 'This paragraph sits inside a box border.'),
			text(72, 590, 'Paragraph after the boxed one.'),
		].join('');

		const { docx, report } = await convertPdf(simplePdf(ops));
		const xml = await (await JSZip.loadAsync(docx)).file('word/document.xml')!.async('string');

		expect(xml).not.toContain('<wp:anchor');
		expect(report.pages[0]!.notes.some((n) => n.includes('Vector drawings'))).toBe(false);
		expect(xml).toContain('<w:pBdr>');
		expect(xml).toContain('<w:top w:val="single" w:sz="8"');
		expect(xml).toContain('<w:bottom w:val="single" w:sz="8"');
		expect(xml).toContain('<w:left w:val="single" w:sz="8"');
		expect(xml).toContain('<w:right w:val="single" w:sz="8"');

		// Verify loadDocx reads it back as paragraph borders on the middle paragraph only.
		const { model } = await importPdf(simplePdf(ops));
		expect(model.blocks).toHaveLength(3);
		const p0 = model.blocks[0]!;
		const p1 = model.blocks[1]!;
		const p2 = model.blocks[2]!;
		expect(p0.type === 'paragraph' && !p0.borders).toBe(true);
		expect(p1.type === 'paragraph' && !!p1.borders?.top && !!p1.borders?.bottom).toBe(true);
		expect(p2.type === 'paragraph' && !p2.borders).toBe(true);
	});

	it('keeps a 3-item group of dotted numbered clauses (1.1, 1.2, 1.3) as a list rather than a borderless table (#576)', async () => {
		const ops = [
			text(72, 720, '1. Conduct of the review', 12),
			text(72, 695, '1.1'),
			text(115, 695, 'First clause text describing the initial step of the review.'),
			text(72, 675, '1.2'),
			text(115, 675, 'Second clause text describing the follow-up assessment.'),
			text(72, 655, '1.3'),
			text(115, 655, 'Third clause text describing the final sign-off procedure.'),
			text(72, 625, '2. Follow-up', 12),
			text(72, 600, '2.1'),
			text(115, 600, 'First follow-up action item for the team.'),
			text(72, 580, '2.2'),
			text(115, 580, 'Second follow-up action item for management.'),
		].join('');

		const { model } = await importPdf(simplePdf(ops));
		// None of the clauses should become a borderless table.
		expect(model.blocks.some((b) => b.type === 'table')).toBe(false);
		const listItems = model.blocks.filter((b) => b.type === 'paragraph' && b.numbering);
		expect(listItems.length).toBeGreaterThanOrEqual(5);
	});
});
