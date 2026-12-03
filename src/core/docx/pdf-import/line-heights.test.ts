import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { buildPdf, stream } from '../../pdf/test-support/build';
import { convertPdf } from './index';

const text = (x: number, y: number, words: string, size = 11, font = 'F1') =>
	`BT /${font} ${size} Tf ${x} ${y} Td (${words}) Tj ET `;

/** Builds a multi-page A4 PDF (595.3 x 841.9 pt) with Helvetica regular (/F1) and bold (/F2). */
function a4Pdf(pageStreams: string[]): Uint8Array {
	const pageIds: number[] = [];
	const objects: (string | Uint8Array)[] = [
		'<< /Type /Catalog /Pages 2 0 R >>',
		'',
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

async function documentXml(pdf: Uint8Array): Promise<string> {
	const { docx } = await convertPdf(pdf);
	return (await JSZip.loadAsync(docx)).file('word/document.xml')!.async('string');
}

describe('space between lines of different heights', () => {
	it('puts the descent of the line before and the ascent of the next between their baselines', async () => {
		// An 11 pt line, then a 16 pt line 30 pt lower: Helvetica lines are 1.15 em high, and 80 % of
		// a line is above its baseline, so 30 - 12.65 - 0.8 * (18.4 - 12.65) = 12.75 pt remain.
		const pdf = a4Pdf([
			text(70.8, 760, 'A short opening line ends here.') +
				text(70.8, 730, 'A larger line follows.', 16) +
				text(70.8, 700, 'Then the body goes on as before.'),
		]);
		const xml = await documentXml(pdf);
		const at = xml.indexOf('A larger line follows.');
		expect(xml.slice(xml.lastIndexOf('<w:p>', at), at)).toContain('w:before="255"');
	});
});
