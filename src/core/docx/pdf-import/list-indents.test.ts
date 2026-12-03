import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { buildPdf, stream } from '../../pdf/test-support/build';
import { convertPdf } from './index';

const text = (x: number, y: number, words: string, size = 11, font = 'F1') =>
	`BT /${font} ${size} Tf ${x} ${y} Td (${words}) Tj ET `;

/** Builds a multi-page A4 PDF (595.3 x 841.9 pt) with Helvetica regular (/F1) and bold (/F2). */
function a4Pdf(pageStreams: string[]): Uint8Array {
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
		const contentId = pageId + 1;
		pageIds.push(pageId);
		objects.push(
			`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595.3 841.9] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${contentId} 0 R >>`,
		);
		objects.push(stream('', content));
	}
	objects[1] = `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pageIds.length} >>`;
	return buildPdf(objects);
}

describe('PDF import: list items whose next lines go back under the marker', () => {
	const documentXml = async (pdf: Uint8Array) =>
		(await JSZip.loadAsync((await convertPdf(pdf)).docx))
			.file('word/document.xml')!
			.async('string');

	it('writes them without a hanging indent, with a tab stop after the marker', async () => {
		const item = (y: number, first: string, next: string) =>
			text(70.8, y, '-') + text(88.8, y, first) + text(70.8, y - 14.5, next);
		const pdf = a4Pdf([
			item(
				760,
				'Item 1 of the list, lorem ipsum dolor sit amet',
				'and its second line under the dash',
			) +
				item(
					720,
					'Item 2 of the list, lorem ipsum dolor sit amet',
					'and its second line under the dash',
				) +
				item(
					680,
					'Item 3 of the list, lorem ipsum dolor sit amet',
					'and its second line under the dash',
				),
		]);
		const xml = await documentXml(pdf);
		const items = xml.split('<w:p>').filter((p) => p.includes('<w:numPr>'));
		expect(items.length).toBeGreaterThan(1);
		for (const p of items) {
			expect(p).not.toContain('w:hanging');
			expect(p).toMatch(/w:firstLine="0"/);
			expect(p).toContain('<w:tabs>');
		}
	});
});
