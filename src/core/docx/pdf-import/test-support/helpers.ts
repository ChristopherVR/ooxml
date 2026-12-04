import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import type { PdfFontInfo, PdfTextSpan } from '../../../pdf/index';
import { buildPdf, stream } from '../../../pdf/test-support/build';
import { convertPdf } from '../index';

const font = (bold = false): PdfFontInfo => ({
	name: 'Calibri',
	family: 'Calibri',
	bold,
	italic: false,
	serif: false,
	monospace: false,
});

/** A Calibri 11 span about 5 points a character wide, unless `width` says otherwise. */
export const span = (
	text: string,
	x: number,
	y: number,
	bold = false,
	width = text.length * 5,
): PdfTextSpan => ({
	text,
	x,
	y,
	width,
	fontSize: 11,
	font: font(bold),
	color: '#000000',
	angle: 0,
	rise: 0,
});

export const AREA = { left: 70, right: 520 };
export const PITCH = 13.4;

/** A content-stream text object: `words` at (`x`, `y`) in font resource `font`. */
export const pdfText = (x: number, y: number, words: string, size = 11, font = 'F1') =>
	`BT /${font} ${size} Tf ${x} ${y} Td (${words}) Tj ET `;

/** Builds a multi-page A4 PDF (595.3 x 841.9 pt) with Helvetica regular (/F1) and bold (/F2). */
export function a4Pdf(pageStreams: string[]): Uint8Array {
	// Object 1: Catalog, 2: Pages, 3: F1, 4: F2, then for each page: Page obj + Content stream obj.
	const pageIds: number[] = [];
	const objects: (string | Uint8Array)[] = [
		'<< /Type /Catalog /Pages 2 0 R >>',
		'', // placeholder for Pages
		'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
		'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>',
	];
	for (const content of pageStreams) {
		const pageId = objects.length + 1;
		pageIds.push(pageId);
		objects.push(
			`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595.3 841.9] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${pageId + 1} 0 R >>`,
		);
		objects.push(stream('', content));
	}
	objects[1] = `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pageIds.length} >>`;
	return buildPdf(objects);
}

/** The `word/document.xml` of a PDF once converted. */
export async function documentXml(pdf: Uint8Array): Promise<string> {
	const { docx } = await convertPdf(pdf);
	return (await JSZip.loadAsync(docx)).file('word/document.xml')!.async('string');
}

/** The body paragraphs of a fixture PDF once imported: their XML and their text. */
export async function importedParagraphs(name: string) {
	const bytes = await readFile(new URL(`../__fixtures__/${name}`, import.meta.url));
	const xml = await documentXml(bytes);
	return [...xml.matchAll(/<w:p\b[\s\S]*?<\/w:p>/g)].map((match) => ({
		xml: match[0],
		text: [...match[0].matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map((text) => text[1]).join(''),
	}));
}
