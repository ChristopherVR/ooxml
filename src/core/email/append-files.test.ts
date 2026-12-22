import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { encodePng } from '../drawingml/raster-encode';
import { ieeeCrc32 } from '../digest/crc32';
import { openPdf } from '../pdf';
import { PdfDocument } from '../pdf/document';
import type { PdfStream } from '../pdf/objects';
import { latin1 } from './charsets';
import type { EmailAttachment, EmailMessage } from './model';
import { exportEmailPdf, type EmailPdfOptions } from './pdf-export';
import { htmlMessage } from './test-support/pdf-print';

const fixture = (path: string) => new Uint8Array(readFileSync(new URL(path, import.meta.url)));
const PNG = encodePng(4, 2, new Uint8Array(24).fill(255));
const utf8 = (text: string) => new TextEncoder().encode(text);
const file = (name: string, bytes: Uint8Array, more: Partial<EmailAttachment> = {}) => ({
	name,
	mimeType: 'application/octet-stream',
	bytes,
	inline: false,
	...more,
});
const withFiles = (...attachments: EmailAttachment[]): EmailMessage =>
	htmlMessage('<p>Body</p>', { attachments });

async function print(message: EmailMessage, options: EmailPdfOptions = {}) {
	const result = await exportEmailPdf(message, { appendAttachments: true, ...options });
	const pdf = await openPdf(result.bytes);
	const texts: string[] = [];
	for (let index = 0; index < pdf.pageCount; index++)
		texts.push((await pdf.page(index)).spans.map((span) => span.text).join(' '));
	expect(result.report.pages).toBe(pdf.pageCount);
	return { ...result, texts };
}

describe('appendAttachments', () => {
	it('is off by default', async () => {
		const { report } = await exportEmailPdf(withFiles(file('a.png', PNG)));
		expect(report.appended).toBeUndefined();
		expect(report.pages).toBe(1);
	});

	it('adds PDF, picture, Word, Excel, PowerPoint, CSV and message pages in order', async () => {
		const inner = await exportEmailPdf(htmlMessage('<p>From a PDF</p>'));
		const { report, texts } = await print(
			withFiles(
				file('a.pdf', inner.bytes),
				file('b.png', PNG),
				file('c.docx', fixture('../docx/__fixtures__/chart.docx')),
				file('d.csv', utf8('Fruit,Count\nPear,3\n')),
				file('e.pptx', fixture('../pptx/__tests__/fixtures/effect-sound-builtin.pptx')),
				file('f', new Uint8Array(), {
					message: htmlMessage('<p>Attached note</p>', {
						attachments: [file('g.csv', utf8('Deep,1\n'))],
					}),
				}),
				file('h.eml', utf8('Subject: H\r\n\r\nPlain eml')),
			),
		);
		expect(report.appended?.map(({ name, reason }) => [name, reason])).toEqual([
			['a.pdf', undefined],
			['b.png', undefined],
			['c.docx', undefined],
			['d.csv', undefined],
			['e.pptx', undefined],
			['f', undefined],
			['h.eml', undefined],
		]);
		expect(texts[0]).toContain('Attached files');
		expect(texts[0]).toContain('a.pdf: 1 page.');
		const all = texts.join('|');
		const order = ['From a PDF', 'Pear', 'Attached note', 'Deep', 'Plain eml'].map((text) =>
			all.indexOf(text),
		);
		expect(order.every((at) => at > 0)).toBe(true);
		expect([...order].sort((a, b) => a - b)).toEqual(order);
	}, 60_000);

	it('names every file it leaves out, and why', async () => {
		const { report, texts } = await print(
			withFiles(
				file('tool.exe', utf8('MZ')),
				file('broken.pdf', utf8('%PDF-1.7 nothing')),
				file('broken.docx', utf8('PK\x03\x04junk')),
				file('locked.pptx', fixture('../pptx/__tests__/fixtures/encrypted.ppt'), {
					name: 'locked.ppt',
				}),
				file('picture.png', PNG.subarray(0, 20)),
			),
		);
		const reasons = Object.fromEntries(
			report.appended!.map(({ name, reason, pages }) => [name, `${pages} ${reason}`]),
		);
		const damaged = '0 the file is damaged, too large or could not be printed';
		expect(reasons).toEqual({
			'tool.exe': '0 this kind of file is not printed',
			'broken.pdf': damaged,
			'broken.docx': damaged,
			'locked.ppt': '0 the file is protected',
			'picture.png': damaged,
		});
		expect(texts).toHaveLength(1);
		expect(texts[0]).toContain('tool.exe: not added, this kind of file is not printed.');
	});

	it('keeps to its limits over attached messages too', async () => {
		const png = (name: string) => file(name, PNG);
		const reasons = async (message: EmailMessage, append: EmailPdfOptions['appendAttachments']) =>
			(await print(message, { appendAttachments: append! })).report.appended!.map(
				({ reason, pages }) => reason ?? pages,
			);
		const two = withFiles(png('a.png'), png('b.png'));
		expect(await reasons(two, { maxFiles: 1 })).toEqual([1, 'too many files are attached']);
		expect(await reasons(two, { maxPages: 1 })).toEqual([
			1,
			'the attached files have too many pages',
		]);
		expect(await reasons(two, { maxFileBytes: 10 })).toEqual([
			'the file is too large',
			'the file is too large',
		]);
		expect(await reasons(two, { maxTotalBytes: PNG.length })).toEqual([1, 'the file is too large']);
		const long = await exportEmailPdf(htmlMessage('<p>x</p>'.repeat(200)));
		expect(long.report.pages).toBeGreaterThan(1);
		expect(await reasons(withFiles(file('a.pdf', long.bytes)), { maxPages: 1 })).toEqual([
			'the attached files have too many pages',
		]);
		const nested = withFiles(file('m', new Uint8Array(), { message: two }), png('c.png'));
		// The message, its first picture, and then no more.
		expect(await reasons(nested, { maxFiles: 2 })).toEqual([2, 'too many files are attached']);
		expect(await reasons(nested, { maxDepth: 0 })).toEqual([
			'messages are attached within messages too deeply',
			1,
		]);
		// A message that holds itself.
		const loop = withFiles();
		loop.attachments.push(file('loop', new Uint8Array(), { message: loop }));
		expect(await reasons(loop, true)).toEqual([3]);
	});

	it('turns a picture upright, as its Exif orientation says', async () => {
		// An eXIf chunk after the header: big-endian TIFF, one entry, orientation 6.
		const tiff = [
			0x4d, 0x4d, 0, 42, 0, 0, 0, 8, 0, 1, 1, 0x12, 0, 3, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0,
		];
		const data = Uint8Array.of(0x65, 0x58, 0x49, 0x66, ...tiff);
		const crc = new DataView(new ArrayBuffer(4));
		crc.setUint32(0, ieeeCrc32(data));
		const sum = new Uint8Array(crc.buffer);
		const png = Uint8Array.of(
			...PNG.subarray(0, 33),
			0,
			0,
			0,
			tiff.length,
			...data,
			...sum,
			...PNG.subarray(33),
		);
		const { bytes } = await print(withFiles(file('a.png', png)));
		const document = await PdfDocument.open(bytes);
		const contents = await document.resolve(document.pages[1]!.dict.get('Contents'));
		const drawn = latin1(await document.streamBytes(contents as PdfStream));
		// 4 x 2 pixels stand 2 wide and 4 high.
		expect(drawn).toMatch(/1\.5 0 0 3 54 \S+ cm\s+0 -1 1 0 0 1 cm/);
	});

	it('leaves attached PDF files out of a PDF/A file', async () => {
		const inner = await exportEmailPdf(htmlMessage('<p>x</p>'));
		const { report } = await print(withFiles(file('a.pdf', inner.bytes)), { pdfA: true });
		expect(report.appended).toEqual([
			{ name: 'a.pdf', pages: 0, reason: 'a PDF file is not added to a PDF/A file' },
		]);
	});
});
