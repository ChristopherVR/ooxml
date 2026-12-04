import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { buildPdf, stream } from '../../pdf/test-support/build';
import { assemble } from './assemble';
import { convertPdf } from './index';
import { pageLines } from './lines';
import { singlePageFooter } from './stories';
import type { PdfFontInfo, PdfTextSpan } from '../../pdf/index';

const FONT: PdfFontInfo = {
	name: 'Calibri',
	family: 'Calibri',
	bold: false,
	italic: false,
	serif: false,
	monospace: false,
};

const span = (text: string, y: number, fontSize = 11, x = 72): PdfTextSpan => ({
	text,
	x,
	y,
	width: text.length * fontSize * 0.5,
	fontSize,
	font: FONT,
	color: '#000000',
	angle: 0,
	rise: 0,
});

/** Body lines every `pitch` points from `from` to `to` (baselines, from the top of an A4 page). */
const body = (from: number, to: number, pitch = 13.4) => {
	const spans: PdfTextSpan[] = [];
	for (let y = from; y <= to; y += pitch) spans.push(span(`Body line at ${Math.round(y)}`, y));
	return spans;
};

const page = (spans: PdfTextSpan[]) => ({ lines: pageLines(0, spans).lines, height: 842 });

describe('the footer of a one-page PDF', () => {
	it('takes the lines at the bottom, well apart from the text above, off the page', () => {
		const sheet = page([
			...body(100, 600),
			span('Company address, 1 Main Street', 808, 7, 150),
			span('Second line of the foot', 818, 6.5, 140),
		]);
		const footer = singlePageFooter(sheet);
		expect(footer?.kind).toBe('footer');
		expect(footer?.lines.map((line) => line.text)).toEqual([
			'Company address, 1 Main Street',
			'Second line of the foot',
		]);
		expect(footer!.distance).toBeGreaterThan(18);
		expect(footer!.distance).toBeLessThan(24);
		expect(sheet.lines.some((line) => line.baseline > 800)).toBe(false);
	});

	it('takes a small logo beside the foot along, anchored where it was', () => {
		const logo = {
			kind: 'picture' as const,
			page: 0,
			align: 'left' as const,
			data: new Uint8Array([1, 2, 3]),
			format: 'png' as const,
			width: 60,
			height: 20,
			top: 790,
			x: 60,
		};
		const sheet = {
			...page([...body(100, 600), span('Company address', 808, 7, 300)]),
			pictures: [logo],
		};
		const footer = singlePageFooter(sheet);
		expect(footer?.pictures?.map((pic) => pic.anchor)).toEqual([
			{ x: 60, y: 790, behindDoc: false },
		]);
		expect(sheet.pictures).toEqual([]);
		expect(footer!.distance).toBeCloseTo(842 - 810, 0);
	});

	it('lets the text run down to the footer, not stop where it ended', () => {
		const sheet = page([...body(100, 600), span('Company address, 1 Main Street', 808, 7, 150)]);
		const footer = singlePageFooter(sheet)!;
		const { sections } = assemble(
			[{ width: 595.3, height: 842, lines: sheet.lines, pictures: [] }],
			{ left: 72, right: 520 },
			11,
			[footer],
		);
		const top = Math.min(...footer.lines.map((line) => line.top));
		expect(sections[0]!.margins.bottom).toBeCloseTo(842 + 2 - top, 1);
		expect(sections[0]!.margins.bottom).toBeLessThan(842 - 600);
	});

	it('leaves body text that runs down to the bottom', () => {
		const sheet = page(body(100, 800));
		const count = sheet.lines.length;
		expect(singlePageFooter(sheet)).toBeUndefined();
		expect(sheet.lines).toHaveLength(count);
	});

	it('leaves a page with nothing in the bottom band, or nothing above it', () => {
		expect(singlePageFooter(page(body(100, 500)))).toBeUndefined();
		expect(singlePageFooter(page([span('Only a foot', 810, 8)]))).toBeUndefined();
	});

	it('leaves the last of evenly spaced paragraphs that runs into the bottom band', () => {
		const spans: PdfTextSpan[] = [];
		for (let y = 100; y <= 810; y += 30) spans.push(span(`Item ${Math.round(y)}`, y));
		expect(singlePageFooter(page(spans))).toBeUndefined();
	});

	it('leaves a foot that a table above reaches into', () => {
		const sheet = {
			...page([...body(100, 400), span('Foot line', 810, 8)]),
			tables: [{ top: 420, bottom: 805 }],
		};
		expect(singlePageFooter(sheet)).toBeUndefined();
	});
});

describe('the footer of a one-page PDF, through the import', () => {
	it('takes a logo beside the text of the foot into the footer with it', async () => {
		const H = 842;
		const rgb = new Uint8Array([0, 80, 160, 0, 80, 160, 0, 80, 160, 0, 80, 160]);
		const ops: string[] = [];
		for (let top = 100, n = 1; top <= 400; top += 14, n++)
			ops.push(`BT /F1 11 Tf 71 ${H - top} Td (Body line ${n} of the letter) Tj ET`);
		ops.push(`BT /F1 9 Tf 71 ${H - 790} Td (Company name and street address) Tj ET`);
		ops.push(`q 60 0 0 30 400 ${H - 805} cm /Im1 Do Q`);
		const pdf = buildPdf([
			'<< /Type /Catalog /Pages 2 0 R >>',
			'<< /Type /Pages /Count 1 /Kids [5 0 R] >>',
			'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
			stream(
				'/Type /XObject /Subtype /Image /Width 2 /Height 2 /ColorSpace /DeviceRGB /BitsPerComponent 8',
				rgb,
			),
			`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 ${H}] /Resources << /Font << /F1 3 0 R >> /XObject << /Im1 4 0 R >> >> /Contents 6 0 R >>`,
			stream('', ops.join(' ')),
		]);
		const zip = await JSZip.loadAsync((await convertPdf(pdf)).docx);
		const document = await zip.file('word/document.xml')!.async('string');
		const footers = await Promise.all(
			zip.file(/^word\/footer\d*\.xml$/).map((file) => file.async('string')),
		);
		const footer = footers.find((xml) => xml.includes('Company name'));
		expect(footer).toBeDefined();
		expect(footer).toContain('<w:drawing>');
		expect(document).not.toContain('Company name');
		expect(document).not.toContain('<w:drawing>');
	});
});
