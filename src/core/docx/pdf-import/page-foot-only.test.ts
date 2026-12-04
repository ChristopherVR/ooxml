import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { buildPdf, stream } from '../../pdf/test-support/build';
import { convertPdf } from './index';
import { pdfText } from './test-support/helpers';

const H = 842;

/**
 * Two A4 pages as Word prints a different first page: page 1 holds a short letter and no page
 * number, page 2 nothing but a 6 pt page number 16 pt above its bottom edge, over a page-sized
 * background picture.
 */
function pageNumberOnPageTwo(): Uint8Array {
	const first: string[] = [];
	for (let n = 1, y = H - 80; n <= 12; n++, y -= 14)
		first.push(pdfText(72, y, `Body line ${n} of the first page of the letter`));
	const second = `q 595 0 0 ${H} 0 0 cm /Im1 Do Q ${pdfText(280, 18, '2 / 2', 6)}`;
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

describe('a page that holds only its foot', () => {
	it('keeps a page number shown on page 2 only on a page of its own (#736)', async () => {
		const zip = await JSZip.loadAsync((await convertPdf(pageNumberOnPageTwo())).docx);
		const xml = await zip.file('word/document.xml')!.async('string');
		const paragraphs = [...xml.matchAll(/<w:p\b[\s\S]*?<\/w:p>/g)].map((match) => match[0]);
		const number = paragraphs.find((paragraph) => paragraph.includes('2 / 2'));
		expect(number).toContain('<w:pageBreakBefore/>');
		expect(paragraphs.filter((paragraph) => paragraph.includes('Body line'))).not.toContain(number);
	});
});
