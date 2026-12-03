import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { inflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { describe, expect, it } from 'vitest';
import { exportDocxPdf } from './export-pdf';
import { corpusFonts } from './__fixtures__/pdfa-corpus';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const measurer = createFakeMeasurer();
/** The synthetic font under one family only, so other families are substitutions. */
const fonts = corpusFonts().filter((font) => font.family === 'Arial' && !font.bold && !font.italic);

/** The raw file and its decoded page content streams. */
function inspect(bytes: Uint8Array) {
	const raw = Buffer.from(bytes).toString('latin1');
	const streams: string[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		if (/\/Filter \/FlateDecode/.test(match[1]!) && !/\/Subtype|\/Length1|\/N 3/.test(match[1]!))
			streams.push(inflateSync(bytes.subarray(start, start + length)).toString('latin1'));
	}
	return { raw, content: streams.filter((stream) => !stream.includes('begincmap')).join('\n') };
}

async function docx(body: string, header?: string) {
	const zip = new JSZip();
	const reference = header ? '<w:headerReference w:type="default" r:id="rH"/>' : '';
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}<w:sectPr>${reference}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	if (header) {
		zip.file(
			'word/_rels/document.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rH" Type="${R}/header" Target="header1.xml"/></Relationships>`,
		);
		zip.file('word/header1.xml', `<w:hdr xmlns:w="${W}" xmlns:r="${R}">${header}</w:hdr>`);
	}
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

const paragraph = (text: string, family: string) =>
	`<w:p><w:r><w:rPr><w:rFonts w:ascii="${family}" w:hAnsi="${family}"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;

describe('exportDocxPdf PDF/A', () => {
	it.each([1, 2, 3] as const)('declares PDF/A-%ib when requested', async (part) => {
		const { model } = await docx(paragraph('Archive', 'Arial'));
		const { bytes, report } = await exportDocxPdf(model, {
			measurer,
			fonts,
			pdfA: { part, level: 'B' },
			taggedPdf: false,
		});
		const { raw } = inspect(bytes);
		expect(raw).toContain(`<pdfaid:part>${part}</pdfaid:part>`);
		expect(raw).toContain('<pdfaid:conformance>B</pdfaid:conformance>');
		expect(raw.startsWith(part === 1 ? '%PDF-1.4' : '%PDF-1.7')).toBe(true);
		expect(raw.includes('/CIDSet')).toBe(part === 1);
		expect(raw.includes('/Group << /Type /Group /S /Transparency')).toBe(part !== 1);
		expect(raw).not.toContain('/StructTreeRoot');
		expect(report.pdfA).toEqual({ conformant: true, part, level: 'B', issues: [] });
	});

	it('writes a PDF/A-3 associated file and additional RDF descriptions', async () => {
		const { model } = await docx(paragraph('Archive', 'Arial'));
		const data = Buffer.from('<invoice/>');
		const options = {
			measurer,
			fonts,
			now: new Date('2026-01-01T12:00:00Z'),
			attachments: [
				{
					name: 'invoice.xml',
					mimeType: 'application/xml',
					data,
					relationship: 'Alternative' as const,
				},
			],
		};
		const { bytes, report } = await exportDocxPdf(model, {
			...options,
			pdfA: { part: 3, level: 'B' },
			xmpExtensions:
				'<rdf:Description rdf:about="" xmlns:fx="urn:example:invoice"><fx:Name>invoice.xml</fx:Name></rdf:Description>',
		});
		const { raw } = inspect(bytes);
		expect(raw).toContain('<fx:Name>invoice.xml</fx:Name>');
		expect(raw).toMatch(/\/AF \[\d+ 0 R\].*\/EmbeddedFiles/);
		expect(raw).toMatch(/\/F \(invoice.xml\) \/UF \(invoice.xml\) \/AFRelationship \/Alternative/);
		const embedded = /\/Type \/EmbeddedFile[^]*?\/Length (\d+) >>\nstream\n/.exec(raw);
		expect(embedded?.[0]).toContain('/Subtype /application#2fxml');
		expect(embedded?.[0]).toContain('/ModDate (D:20260101120000Z)');
		const start = embedded!.index + embedded![0].length;
		expect(inflateSync(bytes.subarray(start, start + Number(embedded![1])))).toEqual(data);
		expect(report.pdfA).toEqual({ conformant: true, part: 3, level: 'B', issues: [] });

		const refused = await exportDocxPdf(model, { ...options, pdfA: { part: 2, level: 'B' } });
		expect(inspect(refused.bytes).raw).not.toContain('/EmbeddedFile');
		expect(refused.report.pdfA?.issues).toEqual([expect.stringContaining('require PDF/A-3')]);
	});

	it('reports malformed XMP while preserving the generated profile metadata', async () => {
		const { model } = await docx(paragraph('Archive', 'Arial'));
		const { bytes, report } = await exportDocxPdf(model, {
			measurer,
			fonts,
			pdfA: { part: 3, level: 'B' },
			xmpExtensions:
				'<rdf:Description xmlns:id="http://www.aiim.org/pdfa/ns/id/"><id:part>9</id:part></rdf:Description>',
		});
		expect(inspect(bytes).raw).toContain('<pdfaid:part>3</pdfaid:part>');
		expect(inspect(bytes).raw).not.toContain('<id:part>9</id:part>');
		expect(report.pdfA?.issues).toEqual([expect.stringContaining('generated metadata')]);
	});

	it('embeds text in families with no font file through a supplied font, as a substitution', async () => {
		const { model } = await docx(paragraph('Segoe text', 'Segoe UI') + paragraph('Own', 'Arial'));
		const archived = await exportDocxPdf(model, { measurer, fonts, pdfA: true });
		const pdf = inspect(archived.bytes);
		expect(pdf.raw).not.toMatch(/\/Subtype \/Type1\b/);
		expect(pdf.raw).toContain('<pdfaid:conformance>U</pdfaid:conformance>');
		expect(archived.report.substitutedFonts).toEqual([
			{ family: 'Segoe UI', standardFont: 'Arial' },
		]);
		expect(archived.report.pdfA).toEqual({ conformant: true, part: 2, level: 'U', issues: [] });
		// Without PDF/A a family the substitution table maps to a supplied file (Segoe UI to Arial)
		// is written with it too, as Word substitutes a missing font; one it does not map keeps a
		// standard font.
		const plain = await exportDocxPdf(model, { measurer, fonts });
		expect(inspect(plain.bytes).raw).not.toContain('/BaseFont /Helvetica');
		expect(plain.report.substitutedFonts).toEqual([{ family: 'Segoe UI', standardFont: 'Arial' }]);
		const unknown = await docx(paragraph('Own', 'Arial') + paragraph('Other', 'Fancy Display'));
		const standard = await exportDocxPdf(unknown.model, { measurer, fonts });
		expect(inspect(standard.bytes).raw).toContain('/BaseFont /Helvetica');
		expect(standard.report.substitutedFonts).toEqual([
			{ family: 'Fancy Display', standardFont: 'Helvetica' },
		]);
	});

	it('embeds chart text, whose family no font file names, for PDF/A', async () => {
		const file = join(import.meta.dirname, '../__fixtures__/chart.docx');
		const { model } = await loadDocx(new Uint8Array(readFileSync(file)));
		const archived = await exportDocxPdf(model, { measurer, fonts, pdfA: true });
		const pdf = inspect(archived.bytes);
		expect(pdf.raw).not.toMatch(/\/Subtype \/Type1\b/);
		expect(archived.report.pdfA?.conformant).toBe(true);
		// The chart's Calibri resolves to the supplied Arial through the substitution table.
		expect(inspect((await exportDocxPdf(model, { measurer, fonts })).bytes).raw).not.toContain(
			'/BaseFont /Helvetica',
		);
	});

	it('names only the families written in standard fonts when the file does not conform', async () => {
		const { model } = await docx(paragraph('AB', 'Segoe UI') + paragraph('\u03b1\u03b2', 'Arial'));
		const { report } = await exportDocxPdf(model, { measurer, fonts, pdfA: true });
		// Greek is in no supplied font: Arial's text falls back to Helvetica; Segoe UI is embedded.
		expect(report.pdfA).toEqual({
			conformant: false,
			part: 2,
			level: 'B',
			issues: [expect.stringMatching(/^Text in Arial uses standard PDF fonts/)],
		});
	});

	it('marks a watermark as an artifact in a tagged PDF', async () => {
		const watermark =
			'<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" id="PowerPlusWaterMarkObject357" o:spid="_x0000_s2049" type="#_x0000_t136" style="position:absolute;width:412pt;height:165pt;rotation:315;z-index:-251658752" fillcolor="silver" stroked="f"><v:fill opacity=".5"/><v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="DRAFT"/></v:shape></w:pict></w:r>';
		const { model } = await docx(paragraph('Body', 'Arial'), `<w:p>${watermark}</w:p>`);
		const tagged = inspect((await exportDocxPdf(model, { measurer, fonts, pdfA: true })).bytes);
		// PDF/UA 7.1: every content item is tagged or an artifact; the watermark was neither.
		expect(tagged.content).toMatch(
			/^[^\n]* cm\n\/Artifact <<\/Type \/Pagination>> BDC\nq\n\/GS\d gs\n[^]*?\] TJ ET[^\n]*\nQ\nEMC\n/,
		);
		const archive1 = await exportDocxPdf(model, { measurer, fonts, pdfA: { part: 1, level: 'B' } });
		expect(archive1.report.pdfA).toEqual({
			conformant: false,
			part: 2,
			level: 'B',
			issues: [expect.stringContaining('forbids transparency')],
		});
		const untagged = inspect(
			(await exportDocxPdf(model, { measurer, fonts, taggedPdf: false })).bytes,
		);
		expect(untagged.content).not.toContain('/Artifact');
	});
});
