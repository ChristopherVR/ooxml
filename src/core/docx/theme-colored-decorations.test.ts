import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { createFakeMeasurer } from './layout/index';
import { adaptDocumentModel } from './layout/adapter';
import type { LayoutParagraph } from './layout/input';
import type { DocumentModel, Paragraph } from './model';
import { loadDocx } from './parse';
import { exportDocxPdf } from './pdf-export/export-pdf';
import { parseTheme } from './theme';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const THEME = readFileSync(
	new URL('./__fixtures__/word-theme-native.xml', import.meta.url),
	'utf8',
);
/** The second theme of `word-theme-tints.json`: accent1 196B24, accent2 0F9ED5. */
const OTHER_THEME = THEME.replace(
	/<a:accent1>.*?<\/a:accent1><a:accent2>.*?<\/a:accent2>/,
	'<a:accent1><a:srgbClr val="196B24" /></a:accent1><a:accent2><a:srgbClr val="0F9ED5" /></a:accent2>',
);
const SHADED =
	'<w:shd w:val="clear" w:color="auto" w:fill="FF00FF" w:themeFill="accent2" w:themeFillShade="56"/>';
const BODY = [
	`<w:p><w:pPr>${SHADED}</w:pPr><w:r><w:t>Direct</w:t></w:r></w:p>`,
	'<w:p><w:r><w:rPr><w:u w:val="single" w:color="FF00FF" w:themeColor="accent1" w:themeTint="5B"/></w:rPr><w:t>Underlined</w:t></w:r></w:p>',
	'<w:p><w:pPr><w:pStyle w:val="Shaded"/></w:pPr><w:r><w:t>Styled</w:t></w:r></w:p>',
	'<w:p><w:pPr><w:pStyle w:val="Shaded"/><w:shd w:val="clear" w:color="auto" w:fill="00FF00"/></w:pPr><w:r><w:t>Own</w:t></w:r></w:p>',
].join('');

async function source(): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>',
	);
	zip.file('word/theme/theme1.xml', THEME);
	zip.file(
		'word/styles.xml',
		`<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Shaded"><w:name w:val="Shaded"/><w:pPr>${SHADED}</w:pPr></w:style></w:styles>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${BODY}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

function painted(model: DocumentModel) {
	const blocks = adaptDocumentModel(model).sections[0]!.blocks as LayoutParagraph[];
	return {
		shading: blocks.map((block) => block.shading),
		underline: blocks[1]!.runs[0]!.underlineColor,
	};
}

/** Every `r g b rg` fill colour the PDF's content streams set, as `RRGGBB`. */
function pdfFills(bytes: Uint8Array): Set<string> {
	const pdf = Buffer.from(bytes).toString('latin1');
	const fills = new Set<string>();
	for (const match of pdf.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		if (!/\/FlateDecode/.test(match[1]!) || /\/Subtype \/Image|\/Length1/.test(match[1]!)) continue;
		const start = match.index + match[0].length;
		const content = inflateSync(bytes.subarray(start, start + length)).toString('latin1');
		for (const [, ...rgb] of content.matchAll(/([\d.]+) ([\d.]+) ([\d.]+) rg/g))
			fills.add(
				rgb
					.map((value) =>
						Math.round(Number(value) * 255)
							.toString(16)
							.padStart(2, '0'),
					)
					.join('')
					.toUpperCase(),
			);
	}
	return fills;
}

// Expected colours are the ones Word 16 caches for these references (`word-theme-tints.json`).
describe('theme-coloured paragraph shading and underlines', () => {
	it('paints the theme colour, not the stale cached one, in Print Layout', async () => {
		const { model } = await loadDocx(await source());
		expect(painted(model)).toEqual({
			shading: ['#582807', undefined, '#582807', '#00FF00'],
			underline: '#BCCCEA',
		});
	});

	it('repaints them when the document theme changes', async () => {
		const { model } = await loadDocx(await source());
		model.theme = parseTheme(OTHER_THEME);
		expect(painted(model)).toEqual({
			shading: ['#053547', undefined, '#053547', '#00FF00'],
			underline: '#91E59C',
		});
	});

	it('draws the same colours in the PDF export', async () => {
		const { model } = await loadDocx(await source());
		const fills = pdfFills((await exportDocxPdf(model, { measurer: createFakeMeasurer() })).bytes);
		expect(fills).toContain('582807');
		expect(fills).toContain('BCCCEA');
		expect(fills).not.toContain('FF00FF');
	});

	it('writes the references back when the paragraph or run changes', async () => {
		const loaded = await loadDocx(await source());
		const [shaded, underlined] = loaded.model.blocks as Paragraph[];
		shaded!.shadingThemeFill = { token: 'accent6', tint: 0x66 / 255 };
		underlined!.runs[0]!.underlineColorTheme = { token: 'accent5', shade: 0xbf / 255 };
		const xml = await (
			await JSZip.loadAsync(await loaded.save(loaded.model))
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml).toMatch(/<w:shd [^>]*w:themeFill="accent6" w:themeFillTint="66"\/>/);
		expect(xml).toMatch(/<w:u w:val="single" [^>]*w:themeColor="accent5" w:themeShade="BF"\/>/);
		const reopened = await loadDocx(await loaded.save(loaded.model));
		const [first, second] = reopened.model.blocks as Paragraph[];
		expect(first!.shadingThemeFill?.token).toBe('accent6');
		expect(second!.runs[0]!.underlineColorTheme?.token).toBe('accent5');
	});
});
