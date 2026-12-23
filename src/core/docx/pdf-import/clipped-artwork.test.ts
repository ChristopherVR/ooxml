import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { buildPdf, stream } from '../../pdf/test-support/build';
import { meshStream } from '../../pdf/test-support/mesh';
import { convertPdf } from './import';

/** A page with a line of text, `content`, and a 40 x 20 picture `/I`. */
const pdf = (content: string) =>
	buildPdf([
		'<< /Type /Catalog /Pages 2 0 R >>',
		'<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 612 792] >>',
		'<< /Type /Page /Parent 2 0 R /Contents 4 0 R /Resources << /Font << /F1 6 0 R >> /XObject << /I 5 0 R >> >> >>',
		stream(
			'',
			`BT /F1 12 Tf 72 700 Td (Body text that is as wide as the column of a page usually is, or nearly so) Tj ET ${content}`,
		),
		stream(
			'/Type /XObject /Subtype /Image /Width 40 /Height 20 /ColorSpace /DeviceGray /BitsPerComponent 8',
			Uint8Array.from({ length: 800 }, (_, index) => index % 256),
		),
		'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
	]);

async function convert(content: string) {
	const { docx } = await convertPdf(pdf(content));
	const xml = await (await JSZip.loadAsync(docx)).file('word/document.xml')!.async('string');
	return { xml };
}

describe('artwork a clipping path cuts', () => {
	it('crops a picture as Word does, around the part that shows', async () => {
		const { xml } = await convert('q 100 300 100 50 re W n 200 0 0 100 80 280 cm /I Do Q');
		expect(xml).toContain('<a:srcRect l="10000" t="30000" r="40000" b="20000"/>');
		expect(xml).toContain(`<wp:extent cx="${100 * 12700}" cy="${50 * 12700}"/>`);
	});

	it('stacks a cut shape under what the page paints after it', async () => {
		const { xml } = await convert(
			'q 100 300 m 300 300 l 200 400 l h W n 0 0 1 rg 100 290 200 80 re f Q 1 0 0 rg 180 310 40 20 re f',
		);
		const [under, over] = [xml.indexOf('0000FF'), xml.indexOf('FF0000')];
		expect(under).toBeGreaterThan(0);
		expect(over).toBeGreaterThan(under);
	});

	it('gives OCR the whole of a cropped scan, and leaves out words the crop hides', async () => {
		const scan = buildPdf([
			'<< /Type /Catalog /Pages 2 0 R >>',
			'<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 600 800] >>',
			'<< /Type /Page /Parent 2 0 R /Contents 4 0 R /Resources << /XObject << /I 5 0 R >> >> >>',
			stream('', '0 0 600 700 re W n 600 0 0 800 0 0 cm /I Do'),
			stream(
				'/Type /XObject /Subtype /Image /Width 6 /Height 8 /ColorSpace /DeviceGray /BitsPerComponent 8',
				new Uint8Array(48).fill(200),
			),
		]);
		const { docx } = await convertPdf(scan, {
			ocr: async ({ image }) => {
				expect(image).toMatchObject({ x: 0, width: 600 });
				expect(image.y).toBeCloseTo(0, 6);
				expect(image.height).toBeCloseTo(800, 6);
				const word = { x: 80, width: 60, height: 12 };
				return [
					{ ...word, y: 40, text: 'Hidden' },
					{ ...word, y: 240, text: 'Shown' },
				];
			},
		});
		const xml = await (await JSZip.loadAsync(docx)).file('word/document.xml')!.async('string');
		expect(xml).toContain('Shown');
		expect(xml).not.toContain('Hidden');
	});

	it('keeps a mesh shading behind the text at its place, and does not take it for a scan', async () => {
		const corners = [
			[0, 0],
			[300, 0],
			[0, 300],
			[300, 300],
		] as [number, number][];
		const mesh = meshStream(
			5,
			corners.map((point, index) => ({ points: [point], colors: [[index / 3, 0, 1]] })),
			{ more: '/VerticesPerRow 2' },
		);
		const page = (text: string) =>
			buildPdf([
				'<< /Type /Catalog /Pages 2 0 R >>',
				'<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 400 400] >>',
				'<< /Type /Page /Parent 2 0 R /Contents 4 0 R /Resources << /Font << /F1 6 0 R >> /Shading << /S 5 0 R >> >> >>',
				stream('', `q 1 0 0 1 50 50 cm /S sh Q ${text}`),
				mesh,
				'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
			]);
		const { docx } = await convertPdf(page('BT /F1 12 Tf 72 300 Td (Over the shading) Tj ET'));
		const xml = await (await JSZip.loadAsync(docx)).file('word/document.xml')!.async('string');
		expect(xml).toContain('behindDoc="1"');
		expect(xml).toContain(`<wp:posOffset>${50 * 12700}</wp:posOffset>`);
		expect(xml).toContain('Over the shading');
		const alone = await convertPdf(page(''));
		expect(alone.warnings.join()).not.toContain('scan');
		const files = Object.keys((await JSZip.loadAsync(alone.docx)).files);
		expect(files).toContain('word/media/pdf-image1.png');
	});
});
