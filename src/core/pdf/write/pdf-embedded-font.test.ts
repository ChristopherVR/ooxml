import { describe, expect, it } from 'vitest';
import { parseTrueType } from '../../text/truetype/parse';
import { writeSfnt } from '../../text/truetype/sfnt-write';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { openPdf } from '..';
import { PdfEmbeddedFont } from './pdf-embedded-font';
import { staticPdfFonts, staticPdfText } from './pdf-static-text';
import { drawSvgLayers } from './pdf-svg';
import { parseSvgMarkup } from './pdf-svg-dom';
import { buildVectorPdf, PdfVectorPage } from './pdf-vector';

const be16 = (v: number) => [(v >> 8) & 255, v & 255];
const be32 = (v: number) => [(v >>> 24) & 255, (v >> 16) & 255, (v >> 8) & 255, v & 255];

/** A one-glyph TrueType font (only `.notdef`, mapped from nothing) with the given `fsType`. */
function font(fsType: number): Uint8Array {
	const head = [
		...be32(0x00010000),
		...Array(14).fill(0),
		...be16(1000),
		...Array(32).fill(0),
		...be16(0),
		...be16(0),
	];
	const hhea = [...be32(0x00010000), ...Array(30).fill(0), ...be16(1)];
	const maxp = [...be32(0x00010000), ...be16(1), ...Array(26).fill(0)];
	const hmtx = [...be16(500), ...be16(0)];
	const loca = [...be16(0), ...be16(0)];
	const cmapSub = [...be16(4), ...be16(24), ...be16(0), ...be16(2), ...Array(6).fill(0)];
	cmapSub.push(...be16(0xffff), ...be16(0), ...be16(0xffff), ...be16(1), ...be16(0));
	const cmap = [...be16(0), ...be16(1), ...be16(3), ...be16(1), ...be32(12), ...cmapSub];
	const os2 = [...Array(8).fill(0), ...be16(fsType), ...Array(86).fill(0)];
	const tables: Array<[string, number[]]> = [
		['OS/2', os2],
		['cmap', cmap],
		['glyf', []],
		['head', head],
		['hhea', hhea],
		['hmtx', hmtx],
		['loca', loca],
		['maxp', maxp],
	];
	const directory: number[] = [];
	const body: number[] = [];
	let offset = 12 + tables.length * 16;
	for (const [name, bytes] of tables) {
		const padded = [...bytes, ...Array((4 - (bytes.length % 4)) % 4).fill(0)];
		directory.push(...[...name].map((c) => c.charCodeAt(0)), ...be32(0), ...be32(offset));
		directory.push(...be32(bytes.length));
		body.push(...padded);
		offset += padded.length;
	}
	return Uint8Array.from([
		...be32(0x00010000),
		...be16(tables.length),
		...Array(6).fill(0),
		...directory,
		...body,
	]);
}

describe('PdfEmbeddedFont embedding permissions', () => {
	const create = (fsType: number) => PdfEmbeddedFont.create({ family: 'Test', data: font(fsType) });

	it('embeds installable, editable and preview & print faces', () => {
		expect(create(0)).toBeDefined();
		expect(create(0x0008)).toBeDefined();
		expect(create(0x0004)).toBeDefined();
	});

	it('refuses restricted, no-subsetting and bitmap-only faces', () => {
		expect(create(0x0002)).toBeUndefined();
		expect(create(0x0100)).toBeUndefined();
		expect(create(0x0200)).toBeUndefined();
	});
});

it('rounds glyph positions in a single-font run when requested', async () => {
	const fonts = staticPdfFonts({ fonts: [{ family: 'Test', data: syntheticTrueType() }] });
	const page = new PdfVectorPage(100, 100);
	staticPdfText(
		'AB',
		{
			family: 'Test',
			size: 10,
			glyphPositionUnit: 0.23,
			roundGlyphPositions: true,
		},
		fonts,
	).paint(page, 10, 40);
	const pdf = await openPdf(buildVectorPdf([page]));
	const [span] = (await pdf.page(0)).spans;
	expect(span?.text).toBe('AB');
	expect(span?.width).toBeCloseTo(13.04, 4);
});

it('fits proportional SVG text advances while preserving the embedded glyph size', async () => {
	const fonts = staticPdfFonts({ fonts: [{ family: 'Test', data: syntheticTrueType() }] });
	const page = new PdfVectorPage(100, 100);
	const svg = await parseSvgMarkup(
		'<svg xmlns="http://www.w3.org/2000/svg" width="100" height="100">' +
			'<text x="10" y="40" font-family="Test" font-size="10" textLength="11.7" ' +
			'data-pdf-proportional-advances="true">AB</text></svg>',
	);
	if (!svg) throw new Error('Expected SVG text');
	drawSvgLayers(page, svg, new Map(), fonts);
	expect(page.content).toMatch(/\/E0 10 Tf.*\[<0001> 60 <0002> 70\] TJ/u);
	const { spans } = await (await openPdf(buildVectorPdf([page]))).page(0);
	expect(spans[0]?.text).toBe('AB');
	expect(spans[0]?.fontSize).toBe(10);
});

it('embeds a Latin ligature and the same standalone glyph with both Unicode mappings', async () => {
	const source = parseTrueType(syntheticTrueType())!;
	const tables = Array.from(
		source.tables,
		([tag, { offset, length }]) => [tag, source.data.subarray(offset, offset + length)] as const,
	);
	const gsub = Uint8Array.from([
		...[1, 0, 10, 30, 44].flatMap(be16), // Header.
		...be16(1),
		...be32(0x6c61746e),
		...[8, 4, 0, 0, 0xffff, 1, 0].flatMap(be16), // Latin script.
		...be16(1),
		...be32(0x6c696761),
		...[8, 0, 1, 0].flatMap(be16), // Standard ligatures.
		...[1, 4, 4, 0, 1, 8].flatMap(be16), // Ligature substitution lookup.
		...[1, 8, 1, 14, 1, 1, 1, 1, 4, 2, 2, 2].flatMap(be16), // A + B uses B's outline.
	]);
	tables.push(['GSUB', gsub]);
	const fonts = staticPdfFonts({ fonts: [{ family: 'Test', data: writeSfnt(tables.sort()) }] });
	const page = new PdfVectorPage(100, 100);
	const style = { family: 'Test', size: 10, latinLigatures: true };
	const ligature = staticPdfText('AB', style, fonts);
	expect(ligature.width).toBeCloseTo(7);
	ligature.paint(page, 10, 80);
	staticPdfText('B', style, fonts).paint(page, 10, 60);
	const { spans } = await (await openPdf(buildVectorPdf([page]))).page(0);
	expect(spans.map(({ text, width }) => [text, width])).toEqual([
		['AB', 7],
		['B', 7],
	]);
});
