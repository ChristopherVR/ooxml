import { expect, it } from 'vitest';
import { syntheticCidFont } from '../../text/truetype/test-support/synthetic-cid-font';
import { KEYED, syntheticOpenType } from '../../text/truetype/test-support/synthetic-opentype';
import { cffKeying } from '../../text/truetype/cff';
import { readCidKeyedCff } from '../../text/truetype/cff-cid';
import { parseTrueType } from '../../text/truetype/parse';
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
	// A `glyf` with no `loca` beside it.
	const data = syntheticOpenType(undefined, ['glyf', new Uint8Array(4)]);
	const openType = await loadOpenTypeReader();
	const font = new PdfFontSet([{ family: 'Synth', data }], { openType }).fonts[0]!;
	expect(font.font.tables.has('glyf')).toBe(true);
	expect(font.whole).toBe(true);
	expect(font.build().fontFile).toEqual(data);
});

it('stays refused where the writer does not ask for it', () => {
	expect(new PdfFontSet([file()]).size).toBe(0);
});

const latin = (bytes: Uint8Array) => String.fromCharCode(...bytes);
const cffOf = (data: Uint8Array) => {
	const { offset, length } = parseTrueType(data, { cff: cffKeying })!.tables.get('CFF ')!;
	return data.slice(offset, offset + length);
};
const cidSet = async (data: Uint8Array) =>
	new PdfFontSet([{ family: 'Synth', data }], { openType: await loadOpenTypeReader() });

it('embeds the glyphs used of a CID-keyed font, addressed by the CIDs of its charset', async () => {
	const font = (await cidSet(syntheticCidFont())).fonts[0]!;
	// Glyphs 1 and 2 are CIDs 20 and 40.
	expect(font.encode('BAB')).toBe('002800140028');
	const page = new PdfVectorPage(100, 100);
	page.embeddedText(font, 12, 0, 0, 'BA');
	const text = latin(buildVectorPdf([page]));
	expect(text).toMatch(/\/Subtype \/CIDFontType0 \/BaseFont \/[A-Z]{6}\+Synth /);
	expect(text).toContain('/CIDSystemInfo << /Registry (Adobe) /Ordering (Japan1) /Supplement 6 >>');
	expect(text).toContain('/W [40 [700] 20 [600]]');
	expect(text).toContain('/Subtype /CIDFontType0C');
	expect(text).not.toContain('/CIDToGIDMap');
	const { fontFile, toUnicode } = font.build();
	expect(toUnicode).toContain('<0028> <0042>\n<0014> <0041>');
	expect(readCidKeyedCff(fontFile, 3)?.cids).toEqual(Uint16Array.of(0, 20, 40));
});

it('embeds a CID-keyed font whole when its licence forbids subsets, and not when it is restricted', async () => {
	const data = syntheticCidFont({ fsType: 0x0100 });
	const font = (await cidSet(data)).fonts[0]!;
	expect(font.encode('A')).toBe('0014');
	expect(font.build()).toMatchObject({
		fontFile: cffOf(data),
		fontFile3: 'CIDFontType0C',
		complete: true,
	});
	expect((await cidSet(syntheticCidFont({ fsType: 0x0002 }))).size).toBe(0);
	expect((await cidSet(syntheticCidFont({ fsType: 0x0200 }))).size).toBe(0);
});

it('embeds a CID-keyed font whole when a glyph cannot be followed, and refuses a damaged one', async () => {
	// Arithmetic in the charstring of `A`.
	const data = syntheticCidFont({ programs: [[140, 141, 12, 10, 14], [14]] });
	const font = (await cidSet(data)).fonts[0]!;
	font.encode('A');
	expect(font.build()).toMatchObject({
		fontFile: cffOf(data),
		fontFile3: 'CIDFontType0C',
		complete: true,
	});
	expect((await cidSet(syntheticOpenType(KEYED))).size).toBe(0);
});

it('takes a CID-keyed font out of a collection, and not a glyph-named one', async () => {
	const inCollection = (whole: Uint8Array) => {
		const header = 16;
		const collection = new Uint8Array(header + whole.length);
		collection.set(whole, header);
		const view = new DataView(collection.buffer);
		const start = [0x74746366, 0x00010000, 1, header];
		start.forEach((value, index) => view.setUint32(index * 4, value));
		// A collection's table offsets count from the start of the file.
		for (let index = 0; index < view.getUint16(header + 4); index++) {
			const at = header + 12 + index * 16 + 8;
			view.setUint32(at, view.getUint32(at) + header);
		}
		return collection;
	};
	const data = syntheticCidFont();
	const [single, collected] = [await cidSet(data), await cidSet(inCollection(data))].map(
		(set) => set.fonts[0]!,
	);
	expect(collected!.encode('A')).toBe(single!.encode('A'));
	expect(collected!.build()).toEqual(single!.build());
	expect((await cidSet(inCollection(syntheticOpenType()))).size).toBe(0);
});
