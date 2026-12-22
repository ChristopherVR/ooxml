import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { PdfDocument } from '../../pdf/document';
import { PdfStream } from '../../pdf/objects';
import { openPdf } from '../../pdf/index';
import { loadDocx } from '../index';
import { pdfGlyphLines } from './__fixtures__/word-sizes/pdf-glyphs';
import { referenceFonts } from './__fixtures__/word-reference/reference';
import { exportDocxPdf } from './index';

const fixtures = ['vml-shape-absolute', 'vml-rect-absolute-control'];
const fixture = (name: string) =>
	new URL(`./__fixtures__/vml-absolute-shapes/${name}.docx`, import.meta.url);

it.each(fixtures)('paints %s behind the body text without moving the text (#657)', async (name) => {
	const { model } = await loadDocx(await readFile(fixture(name)));
	const { bytes, report } = await exportDocxPdf(model, { fonts: referenceFonts() });
	const pdf = await openPdf(bytes);
	expect(pdf.pageCount).toBe(1);
	expect(report.omitted).toEqual([]);
	const page = await pdf.page(0);
	const lines = await pdfGlyphLines(bytes);
	for (const [number, baseline] of [129.38, 176.78, 224.18].entries()) {
		const line = lines.find(({ text }) => text.startsWith('LINE' + (number + 1)));
		expect(line?.x[0]).toBeCloseTo(70.824, 1);
		expect(Math.abs(page.height - (line?.y ?? Infinity) - baseline)).toBeLessThan(1);
	}
	const shape =
		page.rules.find(({ filled, color }) => filled && color === '#d9d9d9') ??
		page.paths?.find(({ fill }) => fill === '#d9d9d9');
	expect(shape).toBeDefined();
	expect(shape?.x0).toBeCloseTo(113.65, 1);
	expect(shape?.x1).toBeCloseTo(318.65, 1);
	expect(Math.abs((shape?.y0 ?? Infinity) - 138.25)).toBeLessThan(1);
	expect((shape?.y1 ?? 0) - (shape?.y0 ?? 0)).toBeCloseTo(120, 1);

	// A background shape must be filled before the page starts drawing text.
	const document = await PdfDocument.open(bytes);
	const content = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(content instanceof PdfStream)) throw new Error('Expected a page content stream');
	const operators = new TextDecoder().decode(await document.streamBytes(content));
	// Rectangles painted on Word's page grid use the even-odd fill operator.
	expect(operators).toMatch(/\nf\*?\n[^]*?\nBT\b/);
	expect(operators.search(/\nf\*?\n/)).toBeLessThan(operators.indexOf('\nBT '));
});

it.each(fixtures)('keeps the %s VML source on an adjacent text edit (#657)', async (name) => {
	const bytes = await readFile(fixture(name));
	const loaded = await loadDocx(bytes);
	const paragraph = loaded.model.blocks[1];
	if (paragraph?.type !== 'paragraph') throw new Error('Expected the anchor paragraph');
	paragraph.runs.push({ text: ' Edited.' });
	const xml = async (docx: Uint8Array) => {
		const zip = await JSZip.loadAsync(docx);
		return (await zip.file('word/document.xml')?.async('string')) ?? '';
	};
	const pict = /<w:pict>[\s\S]+?<\/w:pict>/u;
	const saved = await xml(await loaded.save());
	expect(saved).toContain('Edited.');
	expect(saved.match(pict)?.[0]).toBe((await xml(bytes)).match(pict)?.[0]);
});

it.each([
	['-2050306fd', -2050306 / 65536],
	['30', 30],
])('turns an absolute VML rectangle by its style rotation %s', async (rotation, degrees) => {
	const zip = await JSZip.loadAsync(await readFile(fixture('vml-rect-absolute-control')));
	const xml = await zip.file('word/document.xml')?.async('string');
	if (!xml) throw new Error('Expected the body part');
	zip.file('word/document.xml', xml.replace('height:120pt;', `height:120pt;rotation:${rotation};`));
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes } = await exportDocxPdf(model, { fonts: referenceFonts() });
	const page = await (await openPdf(bytes)).page(0);
	const shape = page.paths?.find(({ fill }) => fill === '#d9d9d9');
	// Word turns the 205 by 120 pt box about its centre (216.15, 198.25): tdf76446's rectangle
	// turned by -2050306fd has the corners of the Word 16 PDF to within 0.01 pt.
	const turn = (degrees * Math.PI) / 180;
	const halfWidth = 102.5 * Math.abs(Math.cos(turn)) + 60 * Math.abs(Math.sin(turn));
	const halfHeight = 102.5 * Math.abs(Math.sin(turn)) + 60 * Math.abs(Math.cos(turn));
	expect(shape?.x0).toBeCloseTo(216.15 - halfWidth, 1);
	expect(shape?.x1).toBeCloseTo(216.15 + halfWidth, 1);
	expect(Math.abs((shape?.y0 ?? Infinity) - (198.25 - halfHeight))).toBeLessThan(1);
	expect((shape?.y1 ?? 0) - (shape?.y0 ?? 0)).toBeCloseTo(2 * halfHeight, 1);
});

it('keeps unsupported absolute freeform geometry out of the text flow (#657)', async () => {
	const zip = await JSZip.loadAsync(await readFile(fixture('vml-shape-absolute')));
	const xml = await zip.file('word/document.xml')?.async('string');
	if (!xml) throw new Error('Expected the body part');
	zip.file('word/document.xml', xml.replace('m,l21600,l21600,21600l,21600xe', 'm@1,@2l@3,@4xe'));
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes, report } = await exportDocxPdf(model, { fonts: referenceFonts() });
	expect(report.notes).toContain('A floating VML shape with unsupported geometry was left out.');
	const lines = await pdfGlyphLines(bytes);
	expect(lines.find(({ text }) => text.startsWith('LINE1'))?.x[0]).toBeCloseTo(70.824, 1);
});

it('draws a picture fill of a shape with two filled paths', async () => {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/a.png"/></Relationships>',
	);
	zip.file(
		'word/media/a.png',
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
		{ base64: true },
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:pict><v:shape style="width:75pt;height:75pt" coordsize="100,100" path="m0,0l40,0,40,100,0,100xem60,0l100,0,100,100,60,100xe"><v:fill type="frame" r:id="rId1"/></v:shape></w:pict></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes, report } = await exportDocxPdf(loaded.model, {
		fonts: referenceFonts(),
		media: loaded.media!,
	});
	expect(report.omitted).toEqual([]);
	const document = await PdfDocument.open(bytes);
	const content = await document.resolve(document.pages[0]?.dict.get('Contents'));
	if (!(content instanceof PdfStream)) throw new Error('Expected a page content stream');
	const operators = new TextDecoder().decode(await document.streamBytes(content));
	expect(operators.match(/ Do\b/g)).toHaveLength(2);
	expect(operators.match(/W\* n/g)).toHaveLength(2);
});
