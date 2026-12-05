import { describe, expect, it } from 'vitest';
import { a4Pdf, documentXml, pdfText as text } from './test-support/helpers';

/** `count` short lines (one paragraph each) from baseline `y` down, 14.5 pt apart. */
const lines = (count: number, y: number, label: string) =>
	Array.from({ length: count }, (_, i) =>
		text(70.8, y - i * 14.5, `${label} line ${i + 1} of the body text.`),
	).join('');

/** The `w:pPr` of the paragraph that holds `words`. */
function paragraphProperties(xml: string, words: string): string {
	const paragraph = [...xml.matchAll(/<w:p\b[\s\S]*?<\/w:p>/g)]
		.map((match) => match[0])
		.find((p) => p.includes(words));
	return paragraph?.match(/<w:pPr>([\s\S]*?)<\/w:pPr>/)?.[1] ?? '';
}

describe('PDF import: the room above the first line of a page (#737)', () => {
	it('keeps the room above a page that ended early and starts lower', async () => {
		// Page 1 fills the text area, page 2 stops a third of the way down (a page break), and
		// page 3 starts 60 pt below the top of the text area (blank lines in the source).
		const xml = await documentXml(
			a4Pdf([
				lines(48, 760, 'Full'),
				lines(12, 760, 'Short'),
				text(70.8, 700, 'Annex starting lower down.') + lines(3, 685.5, 'Annex'),
			]),
		);
		const pPr = paragraphProperties(xml, 'Annex starting lower down.');
		expect(pPr).toContain('<w:pageBreakBefore/>');
		const before = Number(pPr.match(/w:before="(\d+)"/)?.[1]);
		// 60 pt is 1200 twips.
		expect(before).toBeGreaterThan(1140);
		expect(before).toBeLessThan(1260);
		// A page that starts at the top keeps no space before.
		expect(paragraphProperties(xml, 'Short line 1 of')).not.toMatch(/w:before=/);
	});

	it('leaves the room to the flow when it would not have fitted on the previous page', async () => {
		// Page 2 leaves about 60 pt under its last line: enough for page 3's first line, not for
		// the 50 pt above it as well, so the page may have ended for want of room.
		const xml = await documentXml(
			a4Pdf([
				lines(48, 760, 'Full'),
				lines(44, 760, 'Long'),
				text(70.8, 710, 'Paragraph starting lower down.') + lines(3, 695.5, 'Next'),
			]),
		);
		expect(paragraphProperties(xml, 'Paragraph starting lower down.')).not.toMatch(/w:before=/);
	});

	it('leaves the room to the flow when the page that starts lower is full', async () => {
		// Page 3 starts 42 pt below the top of the text area and runs down to the bottom margin:
		// kept, the room above would push its last lines onto a fourth page.
		const xml = await documentXml(
			a4Pdf([
				lines(48, 760, 'Full'),
				lines(12, 760, 'Short'),
				text(70.8, 718, 'Part starting lower down.') + lines(44, 703.5, 'Part'),
			]),
		);
		const pPr = paragraphProperties(xml, 'Part starting lower down.');
		expect(pPr).toContain('<w:pageBreakBefore/>');
		expect(pPr).not.toMatch(/w:before=/);
	});
});
