import { expect, it } from 'vitest';
import { syntheticOpenType } from '../../text/truetype/test-support/synthetic-opentype';
import { loadOpenTypeReader, PdfFontSet } from './pdf-embedded-font';
import { buildVectorPdf, PdfVectorPage } from './pdf-vector';

const file = () => ({ family: 'Synth', data: syntheticOpenType() });

it('embeds an OpenType font with CFF outlines whole, addressed by glyph id', async () => {
	const font = new PdfFontSet([file()], { openType: await loadOpenTypeReader() }).fonts[0]!;
	expect(font.whole).toBe(true);
	const glyphs = [0x41, 0x42].map((code) => font.font.glyphFor(code));
	expect(font.encode('ABA')).toBe(
		[glyphs[0]!, glyphs[1]!, glyphs[0]!].map((id) => id.toString(16).padStart(4, '0')).join(''),
	);
	const page = new PdfVectorPage(100, 100);
	page.embeddedText(font, 12, 0, 0, 'AB');
	const text = String.fromCharCode(...buildVectorPdf([page]));
	expect(text.startsWith('%PDF-1.6')).toBe(true);
	expect(text).toContain('/Subtype /CIDFontType0 /BaseFont /Synth ');
	expect(text).toContain('/FontFile3 ');
	expect(text).toContain('/Subtype /OpenType');
	expect(text).not.toContain('/CIDToGIDMap');
	const widths = glyphs.map((id) => `${id} [${font.pdfGlyphWidth(id)}]`).join(' ');
	expect(text).toContain(`/W [${widths}]`);
	expect(font.build().fontFile).toEqual(file().data);
});

it('goes by the OTTO tag when a CFF font carries a stray glyf table', async () => {
	const data = syntheticOpenType();
	// `post` becomes `glyf`: a table the font does not draw with, and no `loca` beside it.
	const view = new DataView(data.buffer, data.byteOffset);
	const count = view.getUint16(4);
	for (let entry = 12; entry < 12 + count * 16; entry += 16)
		if (view.getUint32(entry) === 0x706f7374) view.setUint32(entry, 0x676c7966);
	const openType = await loadOpenTypeReader();
	const font = new PdfFontSet([{ family: 'Synth', data }], { openType }).fonts[0]!;
	expect(font.font.tables.has('glyf')).toBe(true);
	expect(font.whole).toBe(true);
	expect(font.build().fontFile).toEqual(data);
});

it('stays refused where the writer does not ask for it', () => {
	expect(new PdfFontSet([file()]).size).toBe(0);
});
