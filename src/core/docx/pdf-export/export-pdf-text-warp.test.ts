import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { openPdf } from '../../pdf';
import { exportDocxPdf } from './export-pdf';
import { pdfGlyphLines } from './__fixtures__/word-sizes/pdf-glyphs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const NS = `xmlns:w="${W}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wps="${WPS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"`;
/** Carlito's metrics are Calibri's (`__fixtures__/fonts/README.md`). */
const CALIBRI = {
	family: 'Calibri',
	data: new Uint8Array(
		readFileSync(
			new URL('./__fixtures__/fonts/FixtureMetricSans-Regular.subset.ttf', import.meta.url),
		),
	),
};

/**
 * Issue #750: a 218 x 49 pt WordArt shape 250 pt right of the margin (Letter, 1 inch margins)
 * with Calibri 36 pt centred text, a `textSlantUp` warp and `spAutoFit`.
 */
async function warpedDocument(text: string, warp = 'textSlantUp', style = '') {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body><w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>3175000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="2768600" cy="622300"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="1" name="WordArt 1"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2768600" cy="622300"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></wps:spPr><wps:txbx><w:txbxContent><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="72"/>${style}</w:rPr><w:t>${text}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr wrap="square" fromWordArt="1"><a:prstTxWarp prst="${warp}"><a:avLst/></a:prstTxWarp><a:spAutoFit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r><w:r><w:t>Paragraph that anchors the drawing.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

/** The filled outlines on the page, in drawing order, in points from the top left. */
async function outlines(bytes: Uint8Array) {
	const page = await (await openPdf(bytes)).page(0);
	return (page.paths ?? []).filter((path) => path.fill);
}

/** The ink box of some outlines. */
const ink = (paths: readonly { x0: number; y0: number; x1: number; y1: number }[]) => ({
	x0: Math.min(...paths.map((p) => p.x0)),
	y0: Math.min(...paths.map((p) => p.y0)),
	x1: Math.max(...paths.map((p) => p.x1)),
	y1: Math.max(...paths.map((p) => p.y1)),
});

/** Within 1.5 pt of Word's box `[x0, y0, x1, y1]`. */
function expectBox(box: ReturnType<typeof ink>, word: readonly [number, number, number, number]) {
	const [x0, y0, x1, y1] = word;
	for (const [actual, expected] of [
		[box.x0, x0],
		[box.y0, y0],
		[box.x1, x1],
		[box.y1, y1],
	] as const)
		expect(Math.abs(actual - expected)).toBeLessThan(1.5);
}

describe('exportDocxPdf text box warps (#750)', () => {
	it('wraps WordArt at the shape width, then bends both lines up as one block', async () => {
		const model = await warpedDocument('label every item please');
		const { bytes } = await exportDocxPdf(model, { fonts: [CALIBRI] });
		// The text is written invisibly where it was laid out, two lines broken as Word breaks them.
		const lines = (await pdfGlyphLines(bytes)).map((line) => line.text);
		expect(lines).toEqual(['Paragraphthatanchorsthedrawing.', 'labelevery', 'itemplease']);
		// Each word is its glyph outlines, bent: "label", "every", then "item", "please".
		const paths = await outlines(bytes);
		expect(paths).toHaveLength(4);
		const [label, every, item, please] = paths;
		// Slanted up: each line's second word sits higher than its first.
		expect(every!.y0).toBeLessThan(label!.y0 - 20);
		expect(please!.y0).toBeLessThan(item!.y0 - 20);
		// Word 16 (Save as PDF) draws line 1 at x 335.4 to 528.1, y 80.9 to 135.7 and line 2 at
		// x 329.2 to 532.8 (the text rectangle's width), y 103.8 to 160.1.
		const first = ink([label!, every!]);
		const second = ink([item!, please!]);
		expectBox(first, [335.4, 80.9, 528.1, 135.7]);
		expectBox(second, [329.2, 103.8, 532.8, 160.1]);
	});

	it.each([
		[
			'outlined',
			'<w14:textOutline w14:w="9525"><w14:solidFill><w14:srgbClr w14:val="000000"/></w14:solidFill></w14:textOutline>',
		],
		['shadowed', '<w14:shadow><w14:srgbClr w14:val="0000FF"/></w14:shadow>'],
	])('wraps %s WordArt in PDF without losing its effect (#815)', async (kind, effect) => {
		const fill =
			'<w14:textFill><w14:solidFill><w14:srgbClr w14:val="FF0000"/></w14:solidFill></w14:textFill>';
		const model = await warpedDocument('label every item please', 'textSlantUp', fill + effect);
		const { bytes } = await exportDocxPdf(model, { fonts: [CALIBRI] });
		const page = await (await openPdf(bytes)).page(0);
		expect((await pdfGlyphLines(bytes)).map(({ text }) => text)).toEqual([
			'Paragraphthatanchorsthedrawing.',
			'labelevery',
			'itemplease',
		]);
		const paths = page.paths ?? [];
		const filled = paths.filter((path) => path.fill);
		expect(filled).toHaveLength(4);
		expect(filled[1]!.y0).toBeLessThan(filled[0]!.y0 - 20);
		expect(filled[3]!.y0).toBeLessThan(filled[2]!.y0 - 20);
		if (kind === 'outlined') expect(paths.filter((path) => path.stroke)).toHaveLength(4);
		else expect(page.images?.length).toBeGreaterThan(0);
	});

	it('bends one line across the whole text rectangle', async () => {
		const model = await warpedDocument('label every');
		const { bytes } = await exportDocxPdf(model, { fonts: [CALIBRI] });
		// Word 16: x 329.2 to 532.8, y 80.5 to 115.4.
		expectBox(ink(await outlines(bytes)), [329.2, 80.5, 532.8, 115.4]);
	});

	it('sets each letter of a standard font by the warp, sheared up', async () => {
		const model = await warpedDocument('label every item please');
		const { bytes } = await exportDocxPdf(model, {});
		const raw = Buffer.from(bytes).toString('latin1');
		const content = [...raw.matchAll(/<<([^]*?)>>\nstream\n/g)]
			.filter((match) => /FlateDecode/.test(match[1]!) && !/Length1|Image/.test(match[1]!))
			.map((match) => {
				const start = match.index + match[0].length;
				const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
				return inflateSync(bytes.subarray(start, start + length)).toString('latin1');
			})
			.join('\n');
		// One matrix per visible letter (20 of them): rising to the right, squeezed in height.
		const letters = [...content.matchAll(/^(\S+) (\S+) 0 (\S+) \S+ \S+ cm\nBT \/F\d+ 48 Tf/gm)];
		expect(letters).toHaveLength(20);
		for (const [, along, rise, down] of letters) {
			expect(Number(along)).toBeGreaterThan(1);
			expect(Number(rise)).toBeLessThan(0);
			expect(Number(down)).toBeLessThan(1);
		}
	});

	it('draws the arch warps straight, and says so', async () => {
		const model = await warpedDocument('label every item please', 'textArchUp');
		const { bytes, report } = await exportDocxPdf(model, { fonts: [CALIBRI] });
		expect(await outlines(bytes)).toHaveLength(0);
		expect(report.notes.some((note) => note.includes('drawn as straight lines'))).toBe(true);
	});
});
