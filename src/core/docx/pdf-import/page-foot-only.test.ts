import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { buildPdf, stream } from '../../pdf/test-support/build';
import { convertPdf, type ImportPdfOptions } from './index';
import { readsAsPageNumber } from './later-pages';
import { pdfText } from './test-support/helpers';

const H = 842;

/**
 * Two A4 pages as Word prints a different first page: page 1 holds a short letter and no page
 * number, page 2 nothing but a 6 pt page number (`foot`) 16 pt above its bottom edge, over a
 * page-sized background picture, or the closing `lines` at its top as well.
 */
function pageNumberOnPageTwo(foot = '2 / 2', lines: string[] = []): Uint8Array {
	const first: string[] = [];
	for (let n = 1, y = H - 80; n <= 12; n++, y -= 14)
		first.push(pdfText(72, y, `Body line ${n} of the first page of the letter`));
	const top = lines.map((text, at) => pdfText(72, H - 80 - at * 14, text)).join('');
	const second = `q 595 0 0 ${H} 0 0 cm /Im1 Do Q ${top}${pdfText(280, 18, foot, 6)}`;
	const resources = '<< /Font << /F1 3 0 R >> /XObject << /Im1 4 0 R >> >>';
	return buildPdf([
		'<< /Type /Catalog /Pages 2 0 R >>',
		'<< /Type /Pages /Count 2 /Kids [5 0 R 7 0 R] >>',
		'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
		stream(
			'/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8',
			new Uint8Array(12).fill(240),
		),
		`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 ${H}] /Resources ${resources} /Contents 6 0 R >>`,
		stream('', first.join('')),
		`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 ${H}] /Resources ${resources} /Contents 8 0 R >>`,
		stream('', second),
	]);
}

/** The document part, its section and the stories its section refers to, by reference type. */
async function convert(pdf: Uint8Array, options: ImportPdfOptions = {}) {
	const zip = await JSZip.loadAsync((await convertPdf(pdf, options)).docx);
	const read = (name: string) => zip.file(name)!.async('string');
	const xml = await read('word/document.xml');
	const rels = await read('word/_rels/document.xml.rels');
	const stories: Record<string, string> = {};
	for (const [, kind, type, id] of xml.matchAll(
		/<w:(header|footer)Reference w:type="(\w+)" r:id="(\w+)"\/>/g,
	)) {
		const target = new RegExp(`Id="${id}"[^>]*Target="([^"]+)"`).exec(rels)![1]!;
		stories[`${kind}:${type}`] = await read(`word/${target}`);
	}
	const paragraphs = [...xml.matchAll(/<w:p\b[\s\S]*?<\/w:p>|<w:p\/>/g)].map((match) => match[0]);
	const section = xml.match(/<w:sectPr>[\s\S]*?<\/w:sectPr>(?=<\/w:body>)/)![0];
	return { xml, paragraphs, section, stories };
}

describe('a page that holds only its foot (#736)', () => {
	it('makes a page number shown on page 2 only a footer of the later pages', async () => {
		const { xml, paragraphs, section, stories } = await convert(pageNumberOnPageTwo());
		expect(xml).not.toContain('2 / 2');
		expect(section).toContain('<w:titlePg/>');
		expect(Object.keys(stories).sort()).toEqual(['footer:default', 'footer:first']);
		expect(stories['footer:first']).toMatch(/<w:ftr [^>]*><w:p\/><\/w:ftr>$/);
		const footer = stories['footer:default']!;
		expect(footer).toContain(' PAGE ');
		expect(footer).toContain(' NUMPAGES ');
		// 16 pt from the bottom edge to the foot of the line, as on the page.
		const distance = Number(section.match(/w:footer="(\d+)"/)![1]) / 20;
		expect(distance).toBeGreaterThan(15);
		expect(distance).toBeLessThan(18);
		// The bottom margin leaves room for the footer, not for page 1's blank lower half.
		expect(Number(section.match(/w:bottom="(\d+)"/)![1]) / 20).toBeLessThan(40);
		// Page 2 stays a page of its own, without text.
		expect(paragraphs.at(-1)).toContain('<w:pageBreakBefore/>');
		expect(paragraphs.filter((paragraph) => paragraph.includes('<w:t'))).toHaveLength(1);
	});

	it("takes the page's background picture into the footer that shows on that page only", async () => {
		const { xml, stories } = await convert(pageNumberOnPageTwo());
		expect(xml).not.toContain('<w:drawing>');
		const footer = stories['footer:default']!;
		expect(footer).toContain('behindDoc="1"');
		expect(footer).toContain('<wp:extent cx="7556500" cy="10693400"/>');
	});

	it('leaves the background with the text of a page that has some', async () => {
		const { xml, paragraphs, stories } = await convert(
			pageNumberOnPageTwo('2 / 2', ['A closing line on the second page.']),
		);
		expect(xml).not.toContain('2 / 2');
		expect(stories['footer:default']).toContain(' PAGE ');
		expect(stories['footer:default']).not.toContain('<w:drawing>');
		const closing = paragraphs.find((paragraph) => paragraph.includes('A closing line'));
		expect(closing).toContain('<w:pageBreakBefore/>');
		expect(closing).toContain('behindDoc="1"');
	});

	it('keeps any other line in the foot of page 2 in the body', async () => {
		const { section, paragraphs, stories } = await convert(pageNumberOnPageTwo('Signed in Paris'));
		expect(stories).toEqual({});
		expect(section).not.toContain('<w:titlePg/>');
		const line = paragraphs.find((paragraph) => paragraph.includes('Signed in Paris'));
		expect(line).toContain('<w:pageBreakBefore/>');
	});

	it('keeps the page number on a page of its own, without a later-pages header, when stories are off', async () => {
		const { section, paragraphs, stories } = await convert(pageNumberOnPageTwo(), {
			headersFooters: false,
		});
		const number = paragraphs.find((paragraph) => paragraph.includes('2 / 2'));
		expect(number).toContain('<w:pageBreakBefore/>');
		expect(paragraphs.filter((paragraph) => paragraph.includes('Body line'))).not.toContain(number);
		// The foot says nothing of where page 2's text would start (#696's spacer header).
		expect(stories).toEqual({});
		expect(section).not.toContain('<w:titlePg/>');
	});
});

describe('readsAsPageNumber', () => {
	it.each(['2', '- 2 -', '2 / 2', '2/3', 'Page 2', 'Page 2 of 2', 'Side 2 af 2', '2 z 2', '(2)'])(
		'reads "%s" as the number of page 2',
		(text) => expect(readsAsPageNumber(text, 2)).toBe(true),
	);

	it.each(['1', '2.1 Scope', 'Page 2 of 1', '2 / 2 / 2', 'Signed on 2 May', '12'])(
		'does not read "%s" as the number of page 2',
		(text) => expect(readsAsPageNumber(text, 2)).toBe(false),
	);
});
