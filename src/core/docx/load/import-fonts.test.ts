import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { encodeBase64 } from '../../digest/base64';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { embeddedFontFiles } from '../embedded-fonts';
import type { Paragraph } from '../model';
import { loadDocx } from '../parse';
import { exportDocxPdf } from '../pdf-export';
import { detectDocumentFormat, loadDocument } from './detect';

const encoder = new TextEncoder();
const font = syntheticTrueType();
const png =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/XqkAAAAASUVORK5CYII=';
const namespaces = `xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
	xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
	xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
	xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
	xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
	xmlns:xlink="http://www.w3.org/1999/xlink"
	xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"`;
const mime = 'application/vnd.oasis.opendocument.text';
const declarations = (
	uris: string,
) => `<o:font-face-decls><s:font-face s:name="FaceAlias" svg:font-family="'Imported Face'">
	<svg:font-face-src>${uris}</svg:font-face-src></s:font-face></o:font-face-decls>`;
const styles = `<o:styles><s:default-style s:family="paragraph"><s:text-properties s:font-name="FaceAlias"/></s:default-style></o:styles>`;
const content = (extra = '') => `<o:body><o:text><t:p>AB ${extra}</t:p></o:text></o:body>`;
const binaryData = (value: string) =>
	`<o:binary-data>\n  ${value.slice(0, 40)}\n${value.slice(40)}\n</o:binary-data>`;

function flatText(body: string, mimetype = mime): string {
	return `<?xml version="1.0"?>\n<!-- LibreOffice flat XML -->\n<o:document ${namespaces} o:mimetype="${mimetype}">${body}</o:document>`;
}

function utf16le(value: string): Uint8Array {
	const bytes = new Uint8Array(2 + value.length * 2);
	const view = new DataView(bytes.buffer);
	view.setUint16(0, 0xfeff, true);
	for (let i = 0; i < value.length; i++) view.setUint16(2 + i * 2, value.charCodeAt(i), true);
	return bytes;
}

describe('OpenDocument Text embedded assets', () => {
	it('sniffs UTF-16 flat text and saves its inline picture and font through the Word model', async () => {
		const embedded = `<svg:font-face-uri>${binaryData(encodeBase64(font))}</svg:font-face-uri>`;
		const picture = `<d:frame svg:width="1in" svg:height="1in"><d:image>${binaryData(png)}</d:image></d:frame>`;
		const bytes = utf16le(flatText(declarations(embedded) + styles + content(picture)));
		expect(detectDocumentFormat(bytes)).toBe('fodt');
		const loaded = await loadDocument(bytes);
		expect(loaded.model.characterStyles?.docDefaults.fontFamily).toBe('Imported Face');
		expect(await embeddedFontFiles(loaded.model)).toEqual([
			{ family: 'Imported Face', bold: false, italic: false, data: font },
		]);
		const paragraph = loaded.model.blocks[0] as Paragraph;
		const image = paragraph.runs.find((run) => run.image)?.image;
		expect(image).toMatchObject({ contentType: 'image/png', widthPx: 96, heightPx: 96 });
		expect(encodeBase64(loaded.media!.get(image!.partName)!)).toBe(png);
		paragraph.runs[0]!.text = 'BA ';
		const edited = await loadDocx(await loaded.saveDocx!());
		expect((edited.model.blocks[0] as Paragraph).runs[0]?.text).toBe('BA ');
		expect(edited.media?.size).toBe(1);
		expect((await embeddedFontFiles(edited.model))[0]?.data).toEqual(font);
		const { report } = await exportDocxPdf(edited.model);
		expect(report.embeddedFonts).toContain('Imported Face');
	});

	it('reads package-local face variants from styles.xml and skips external fonts', async () => {
		const zip = new JSZip();
		zip.file('mimetype', mime, { compression: 'STORE' });
		zip.file('content.xml', `<o:document-content ${namespaces}>${content()}</o:document-content>`);
		zip.file(
			'styles.xml',
			`<o:document-styles ${namespaces}>${declarations(`
			<svg:font-face-uri xlink:href="./Fonts/Test%20Face.ttf"/>
			<svg:font-face-uri xlink:href="Fonts/Test%20Face.ttf" loext:font-weight="bold" loext:font-style="italic"/>
			<svg:font-face-uri xlink:href="https://example.invalid/font.ttf"/>`)}${styles}</o:document-styles>`,
		);
		zip.file('Fonts/Test Face.ttf', font);
		const loaded = await loadDocument(
			await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
		);
		expect(await embeddedFontFiles(loaded.model)).toEqual([
			{ family: 'Imported Face', bold: false, italic: false, data: font },
			{ family: 'Imported Face', bold: true, italic: true, data: font },
		]);
		expect(
			loaded.model.warnings.some((warning) => warning.includes('fonts could not be embedded')),
		).toBe(true);
	});

	it('rejects flat spreadsheets, missing text bodies and oversized documents', async () => {
		expect(() =>
			detectDocumentFormat(
				encoder.encode(flatText(content(), 'application/vnd.oasis.opendocument.spreadsheet')),
			),
		).toThrow('Unsupported file');
		await expect(loadDocument(encoder.encode(flatText('<o:body/>')))).rejects.toThrow(
			'no text body',
		);
		await expect(
			loadDocument(encoder.encode(flatText(content())), {
				limits: { maxDocumentPartBytes: 100 },
			}),
		).rejects.toThrow('Flat OpenDocument Text exceeds');
	});
});

function rtfFont(payload: Uint8Array | string): Uint8Array {
	const encoded = typeof payload === 'string' ? encoder.encode(payload) : payload;
	const header = encoder.encode(
		String.raw`{\rtf1\ansi\deff0{\fonttbl{\f0\froman{\*\fontemb\fttruetype{\*\fontfile ignored.ttf}` +
			(typeof payload === 'string' ? ' ' : `\\bin${encoded.length} `),
	);
	const tail = encoder.encode(String.raw`}Imported Face;}}AB\par}`);
	const result = new Uint8Array(header.length + encoded.length + tail.length);
	result.set(header);
	result.set(encoded, header.length);
	result.set(tail, header.length + encoded.length);
	return result;
}

function eot(data: Uint8Array, permissions = 0): Uint8Array {
	const offset = 96; // EOT v1 fixed header + four empty name strings.
	const bytes = new Uint8Array(offset + data.length);
	const view = new DataView(bytes.buffer);
	view.setUint32(0, bytes.length, true);
	view.setUint32(4, data.length, true);
	view.setUint32(8, 0x00010000, true);
	view.setUint32(28, 400, true);
	view.setUint16(32, permissions, true);
	view.setUint16(34, 0x504c, true);
	bytes.set(data, offset);
	return bytes;
}

describe('RTF embedded fonts', () => {
	it.each([
		['hexadecimal sfnt', Array.from(font, (byte) => byte.toString(16).padStart(2, '0')).join('')],
		['binary EOT', eot(font)],
	] as const)('imports a %s payload from the font table', async (_name, payload) => {
		const loaded = await loadDocument(rtfFont(payload));
		expect(loaded.model.characterStyles?.docDefaults.fontFamily).toBe('Imported Face');
		expect(await embeddedFontFiles(loaded.model)).toEqual([
			{ family: 'Imported Face', bold: false, italic: false, data: font },
		]);
	});

	it('keeps the formatting but does not re-embed a restricted EOT face', async () => {
		const loaded = await loadDocument(rtfFont(eot(font, 2)));
		expect(loaded.model.characterStyles?.docDefaults.fontFamily).toBe('Imported Face');
		expect(await embeddedFontFiles(loaded.model)).toEqual([]);
		expect(
			loaded.model.warnings.some((warning) => warning.includes('fonts could not be embedded')),
		).toBe(true);
	});
});
