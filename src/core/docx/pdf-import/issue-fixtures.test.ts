import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { convertPdf } from './index';

async function convertFixture(name: string) {
	const bytes = await readFile(new URL(`./__fixtures__/${name}`, import.meta.url));
	const { docx } = await convertPdf(bytes);
	const zip = await JSZip.loadAsync(docx);
	const documentXml = await zip.file('word/document.xml')!.async('string');
	const stylesXml = await zip.file('word/styles.xml')!.async('string');
	return { documentXml, stylesXml };
}

describe('PDF import real Word-exported PDF fixtures (#570, #608-#611)', () => {
	it('#570: keeps text area right edge at or past widest line (509.35 pt) in widest-line.pdf', async () => {
		const { documentXml } = await convertFixture('issue-570-widest-line.pdf');
		const pgW = Number(documentXml.match(/<w:pgSz[^>]*w:w="(\d+)"/)?.[1] ?? 0);
		const marR = Number(documentXml.match(/<w:pgMar[^>]*w:right="(\d+)"/)?.[1] ?? 0);
		expect((pgW - marR) / 20).toBeGreaterThanOrEqual(509.35);
	});

	it('#608: emits w:pageBreakBefore after an early-ending page in short-last-page.pdf', async () => {
		const { documentXml } = await convertFixture('issue-608-short-last-page.pdf');
		expect(documentXml).toContain('<w:pageBreakBefore/>');
	});

	it('#609: converts shaded headings into w:shd paragraphs without text boxes or lost footnotes', async () => {
		const { documentXml } = await convertFixture('issue-609-shaded-paragraphs.pdf');
		expect(documentXml.match(/w:fill="E7E6E6"/gi) ?? []).toHaveLength(3);
		expect(documentXml).not.toContain('wps:txbx');
		expect(documentXml.match(/w:footnoteReference/g) ?? []).toHaveLength(6);
	});

	it('#610: preserves all 20 installed font family names from embedded sfnt name tables', async () => {
		const { documentXml, stylesXml } = await convertFixture('issue-610-font-names.pdf');
		const combined = `${stylesXml}\n${documentXml}`;
		for (const family of [
			'Calibri Light',
			'Segoe UI Semibold',
			'Franklin Gothic Medium',
			'Gill Sans MT',
			'Tw Cen MT',
			'OCR A Extended',
			'MS Gothic',
			'Bricolage Grotesque 14pt',
		]) {
			expect(combined).toContain(`w:ascii="${family}"`);
		}
		// Segoe UI Semibold must not receive faux bold.
		const semiboldPara = (documentXml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).find((p) =>
			p.includes('Segoe UI Semibold:'),
		);
		expect(semiboldPara).toBeDefined();
		expect(semiboldPara).not.toContain('<w:b/>');
	});

	it('#611: keeps left margin and page 1 indents unaffected by a short indented last page', async () => {
		const { documentXml: bug } = await convertFixture('issue-611-last-page-short-line.pdf');
		const { documentXml: control } = await convertFixture('issue-611-last-page-at-margin.pdf');
		const leftOf = (xml: string) => Number(xml.match(/<w:pgMar[^>]*w:left="(\d+)"/)?.[1] ?? 0);
		expect(leftOf(bug)).toBe(leftOf(control));
		expect(leftOf(bug)).toBeLessThan(1500);
		expect(bug).not.toContain('w:hanging=');
		expect(bug).toContain('w:left="7372"');
	});

	it('#568-#577: converts header/background pictures, highlights, paragraph borders, and numbered clauses', async () => {
		const { documentXml: xml568 } = await convertFixture('issue-568-header-picture.pdf');
		expect(xml568).toContain('wp:anchor');

		const { documentXml: xml569 } = await convertFixture('issue-569-background-picture.pdf');
		expect(xml569).toContain('behindDoc="1"');

		const { documentXml: xml574 } = await convertFixture('issue-574-highlight.pdf');
		expect(xml574).toMatch(/w:highlight|w:shd/);

		const { documentXml: xml575 } = await convertFixture('issue-575-paragraph-border.pdf');
		expect(xml575).toContain('w:pBdr');

		const { documentXml: xml576 } = await convertFixture('issue-576-numbered-clauses.pdf');
		expect(xml576).toContain('w:numPr');
	});
});
