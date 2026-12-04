import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { convertPdf, importPdf } from './index';
import { a4Pdf, documentXml, pdfText as text } from './test-support/helpers';

describe('PDF import regressions (#608, #609, #611)', () => {
	it('adds w:pageBreakBefore when a page ends early and continues at the top of the next (#608)', async () => {
		// Page 1: 12 lines from y=760 down to y=600 (ends at ~1/3 of the A4 page).
		const page1 = Array.from({ length: 12 }, (_, i) =>
			text(70.8, 760 - i * 14.5, `Line ${i + 1} of the first page body text.`),
		).join('');
		// Page 2: one line at the top of the page.
		const page2 = text(70.8, 760, 'Enclosure: schedule');

		const pdf = a4Pdf([page1, page2]);
		const { docx } = await convertPdf(pdf);
		const xml = await (await JSZip.loadAsync(docx)).file('word/document.xml')!.async('string');

		expect(xml).toContain('<w:pageBreakBefore/>');
		const { model } = await importPdf(pdf);
		const enclosure = model.blocks.find(
			(b) => b.type === 'paragraph' && b.runs.some((r) => r.text.includes('Enclosure: schedule')),
		);
		expect(enclosure?.type).toBe('paragraph');
		if (enclosure?.type === 'paragraph') {
			expect(enclosure.pageBreakBefore).toBe(true);
		}
	});

	it('does not add w:pageBreakBefore when page 1 reaches the bottom of the text area (#608 control)', async () => {
		// Page 1: 48 lines filling from y=760 down to y=78.5 (full A4 text area).
		const page1 = Array.from({ length: 48 }, (_, i) =>
			text(70.8, 760 - i * 14.5, `Full page line ${i + 1} with normal body text.`),
		).join('');
		const page2 = text(70.8, 760, 'Continuation on page two.');

		const { docx } = await convertPdf(a4Pdf([page1, page2]));
		const xml = await (await JSZip.loadAsync(docx)).file('word/document.xml')!.async('string');
		expect(xml).not.toContain('<w:pageBreakBefore/>');
	});

	it('converts a filled rectangle backing a single paragraph into w:shd and preserves its footnote call (#609)', async () => {
		// A4 page (height 841.9). Heading at y=700 (top-down ~142), backed by #E7E6E6 rect
		// spanning the full text width (x=69..526, y=696..710.5, height 14.5 pt).
		const ops = [
			text(
				70.8,
				750,
				'Opening paragraph before the shaded heading that reaches the normal right margin of A4 paper.',
			),
			// Paragraph shading rect (#E7E6E6 -> 0.906 0.902 0.902 rg)
			'0.906 0.902 0.902 rg 69 696 457 14.5 re f 0 0 0 rg ',
			// Centred bold heading with superscript footnote call "1"
			text(236, 700, 'Summary of the decisions', 11, 'F2'),
			text(373, 704, '1', 7, 'F2'),
			text(
				70.8,
				660,
				'Following paragraph after the shaded heading that reaches the normal right margin of A4 paper.',
			),
			// Footnote separator rule + footnote at bottom of page
			'0 0 0 RG 0.5 w 70.8 110 m 215 110 l S ',
			text(70.8, 96, '1', 7),
			text(77, 92, 'First footnote text.', 9),
		].join('');

		const pdf = a4Pdf([ops]);
		const { docx, report } = await convertPdf(pdf);
		const zip = await JSZip.loadAsync(docx);
		const xml = await zip.file('word/document.xml')!.async('string');
		const footnotesXml = await zip.file('word/footnotes.xml')?.async('string');

		// No page-anchored text box; the shaded heading stays a body paragraph with w:shd.
		expect(xml).not.toContain('<wp:anchor');
		expect(xml).not.toContain('<wps:txbx');
		expect(report.pages[0]!.notes.some((n) => n.includes('Vector drawings'))).toBe(false);
		expect(xml).toMatch(/<w:shd w:val="clear" w:color="auto" w:fill="E7E6E6"\/>/i);
		expect(xml).toContain('<w:footnoteReference w:id="1"/>');
		expect(footnotesXml).toContain('First footnote text.');

		// Verify loadDocx reads it as a shaded body paragraph in reading order.
		const { model } = await importPdf(pdf);
		expect(model.blocks).toHaveLength(3);
		const heading = model.blocks[1]!;
		expect(heading.type).toBe('paragraph');
		if (heading.type === 'paragraph') {
			expect(heading.shadingFill?.toUpperCase()).toBe('#E7E6E6');
			expect(heading.align).toBe('center');
		}
	});

	it('does not let a short indented paragraph on the last page corrupt page 1 margin or indents (#611)', async () => {
		// Page 1: four multi-line paragraphs at x = 70.8 pt (left margin 1416 twips), right ~520 pt.
		const p1Lines: string[] = [];
		let y = 760;
		for (let p = 0; p < 4; p++) {
			for (let l = 0; l < 3; l++) {
				const lineText =
					l < 2
						? 'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore.'
						: `End of paragraph ${p + 1}.`;
				p1Lines.push(text(70.8, y, lineText));
				y -= 14.5;
			}
			y -= 8;
		}
		// Page 2: one short indented 2-line paragraph at x = 439.4 pt (indent ~368.6 pt = 7372 twips).
		const page2 = [text(439.4, 760, 'Enclosure:'), text(439.4, 745.5, 'schedule')].join('');

		const pdf = a4Pdf([p1Lines.join(''), page2]);
		const { docx } = await convertPdf(pdf);
		const xml = await (await JSZip.loadAsync(docx)).file('word/document.xml')!.async('string');

		// Document left margin stays at ~70.8 pt (1416 twips), NOT clamped to 3969 twips (198.5 pt).
		const leftMarginMatch = xml.match(/<w:pgMar[^>]*w:left="(\d+)"/);
		expect(leftMarginMatch).not.toBeNull();
		expect(Number(leftMarginMatch![1])).toBeGreaterThanOrEqual(1410);
		expect(Number(leftMarginMatch![1])).toBeLessThanOrEqual(1425);

		// No bogus w:hanging on any paragraph.
		expect(xml).not.toContain('w:hanging=');

		// Page 1 paragraphs have no indent; page 2 paragraph has left indent ~7372 twips.
		const { model } = await importPdf(pdf);
		const p1Blocks = model.blocks.filter(
			(b) => b.type === 'paragraph' && b.runs.some((r) => r.text.includes('Lorem ipsum')),
		);
		expect(p1Blocks.length).toBeGreaterThanOrEqual(4);
		for (const block of p1Blocks) {
			if (block.type === 'paragraph') {
				expect(block.indentLeftTwips ?? 0).toBe(0);
				expect(block.hangingTwips ?? 0).toBe(0);
			}
		}
		const p2Block = model.blocks.find(
			(b) => b.type === 'paragraph' && b.runs.some((r) => r.text.includes('Enclosure')),
		);
		expect(p2Block?.type).toBe('paragraph');
		if (p2Block?.type === 'paragraph') {
			expect(p2Block.indentLeftTwips).toBeGreaterThan(7300);
			expect(p2Block.indentLeftTwips).toBeLessThan(7450);
		}
	});
});

describe('PDF import: pages that Word started on purpose', () => {
	const lines = (count: number, from = 760, label = 'Line') =>
		Array.from({ length: count }, (_, i) =>
			text(70.8, from - i * 14.5, `${label} ${i + 1} of the body text on this page.`),
		).join('');
	const BLANK =
		'<w:p><w:pPr><w:pageBreakBefore/><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>';

	it('keeps a blank page between two pages of text', async () => {
		const xml = await documentXml(
			a4Pdf([lines(48), '', text(70.8, 760, 'Text after the blank page.')]),
		);
		expect(xml.split(BLANK).length - 1).toBe(1);
		const after = xml.slice(xml.indexOf(BLANK) + BLANK.length);
		expect(after.indexOf('<w:pageBreakBefore/>')).toBeLessThan(
			after.indexOf('Text after the blank page.'),
		);
	});

	it('keeps a blank last page', async () => {
		const xml = await documentXml(a4Pdf([lines(48), '']));
		expect(xml).toContain(`${BLANK}<w:sectPr`);
	});

	it('starts a new page where the page before left room for several lines', async () => {
		const xml = await documentXml(
			a4Pdf([lines(48), lines(42, 760, 'Second'), text(70.8, 760, 'Heading of the third page')]),
		);
		const at = xml.indexOf('Heading of the third page');
		expect(xml.slice(0, at).lastIndexOf('<w:pageBreakBefore/>')).toBeGreaterThan(
			xml.lastIndexOf('Second 42'),
		);
	});

	it('does not start a new page where only one line would have fitted', async () => {
		const xml = await documentXml(
			a4Pdf([lines(48), lines(47, 760, 'Second'), text(70.8, 760, 'Text of the third page')]),
		);
		expect(xml).not.toContain('<w:pageBreakBefore/>');
	});
});

describe('PDF import: running feet', () => {
	const bodyLines = (count: number) =>
		Array.from({ length: count }, (_, i) =>
			text(70.8, 760 - i * 14.5, `Line ${i + 1} of the body text on this page.`),
		).join('');

	it('takes a repeated page number set right above the footer band into the footer', async () => {
		// The footer block sits in the bottom band; the page number just above it, outside the band.
		const page = (n: number) =>
			bodyLines(20) +
			text(70.8, 95, `Page ${n}`) +
			text(70.8, 72, 'Company name and street address') +
			text(70.8, 60, 'Second line of the footer block');
		const xml = await documentXml(a4Pdf([page(1), page(2), page(3)]));
		expect(xml).not.toContain('Page 1');
		expect(xml).not.toContain('Company name');
	});
});

describe('PDF import: one page of a longer PDF', () => {
	it('finds the foot of the only page imported, as for a one-page PDF', async () => {
		const page = (n: number) =>
			Array.from({ length: 20 }, (_, i) =>
				text(70.8, 760 - i * 14.5, `Line ${i + 1} of page ${n}.`),
			).join('') + text(70.8, 60, `Company name and street address ${n}`, 9);
		const { docx } = await convertPdf(a4Pdf([page(1), page(2)]), { pages: { from: 2, to: 2 } });
		const zip = await JSZip.loadAsync(docx);
		expect(await zip.file('word/document.xml')!.async('string')).not.toContain('Company name');
		const footers = await Promise.all(
			zip.file(/^word\/footer\d*\.xml$/).map((file) => file.async('string')),
		);
		expect(footers.some((xml) => xml.includes('Company name and street address'))).toBe(true);
	});
});

describe('PDF import: running lines a point apart', () => {
	it('takes page 1 into the header when its running line sits a point higher than on the other pages', async () => {
		// A 6 pt bucket puts a baseline of 44.9 pt and one of 45.8 pt (from the top) on either side
		// of its edge (7.48 and 7.63 rounded): page 1's line stayed in its body.
		const body = (n: number) =>
			Array.from({ length: 30 }, (_, i) =>
				text(70.8, 740 - i * 14.5, `Lorem ipsum dolor sit amet ${i + 1} on page ${n}.`),
			).join('');
		const pages = [1, 2, 3].map(
			(n) =>
				text(n === 1 ? 469.2 : 464.7, 841.9 - (n === 1 ? 44.9 : 45.8), `Page ${n} of 3`) + body(n),
		);
		const zip = await JSZip.loadAsync((await convertPdf(a4Pdf(pages))).docx);
		const document = await zip.file('word/document.xml')!.async('string');
		expect(document).not.toContain('Page 1 of 3');
		const headers = await Promise.all(
			zip.file(/^word\/header\d*\.xml$/).map((file) => file.async('string')),
		);
		expect(headers.some((xml) => xml.includes('PAGE'))).toBe(true);
	});
});

describe('PDF import: numbered labels at the top of the pages', () => {
	it('keeps list labels that open most pages in the body', async () => {
		// Each page opens with the label of a numbered item ("10/", "11/", "14/"...) at the same
		// baseline: the numbers neither stay the same nor follow the pages, so no running head.
		const labels = [10, 11, 14, 19, 26, 35];
		const pages = labels.map(
			(label, page) =>
				text(56.7, 841.9 - 81, `${label}/`, 10, 'F2') +
				Array.from({ length: 30 }, (_, i) =>
					text(
						56.7,
						841.9 - 110 - i * 14.5,
						`Lorem ipsum dolor sit amet ${i + 1} on page ${page + 1}.`,
					),
				).join(''),
		);
		const zip = await JSZip.loadAsync((await convertPdf(a4Pdf(pages))).docx);
		const document = await zip.file('word/document.xml')!.async('string');
		for (const label of labels) expect(document).toContain(`${label}/`);
		expect(zip.file(/^word\/header\d*\.xml$/)).toHaveLength(0);
	});

	it('still takes a page number that follows the pages into the header', async () => {
		const pages = [1, 2, 3, 4].map(
			(page) =>
				text(290, 841.9 - 40, `- ${page} -`) +
				Array.from({ length: 30 }, (_, i) =>
					text(
						56.7,
						841.9 - 110 - i * 14.5,
						`Lorem ipsum dolor sit amet ${i + 1} on page ${page}.`,
					),
				).join(''),
		);
		const zip = await JSZip.loadAsync((await convertPdf(a4Pdf(pages))).docx);
		const document = await zip.file('word/document.xml')!.async('string');
		expect(document).not.toContain('- 2 -');
		expect(zip.file(/^word\/header\d*\.xml$/).length).toBeGreaterThan(0);
	});
});
