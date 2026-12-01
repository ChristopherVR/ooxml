// An XML part stored as UTF-16 (legal XML) loads like its UTF-8 original, and the save writes it
// back as a well-formed UTF-8 part (no declaration still naming UTF-16).
import { XMLParser, XMLValidator } from 'fast-xml-parser';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { PptxHandler } from '../../PptxHandler';
import type { PptxSlide } from '../../types';

const FIRST = 'VALID INPUT: café 中文 عربي 😀 🚀';
const SECOND = 'Arabic: مرحبا بالعالم';
const ADDED = 'NEW EDIT AFTER IMPORT';

const texts = (slide: PptxSlide | undefined): string[] =>
	(slide?.elements ?? []).flatMap((element) =>
		'text' in element && typeof element.text === 'string' ? [element.text] : [],
	);

function utf16(text: string, order: 'le' | 'be', bom: boolean): Uint8Array {
	const out = new Uint8Array((text.length + (bom ? 1 : 0)) * 2);
	const view = new DataView(out.buffer);
	let at = 0;
	const put = (unit: number) => {
		view.setUint16(at, unit, order === 'le');
		at += 2;
	};
	if (bom) put(0xfeff);
	for (let i = 0; i < text.length; i++) put(text.charCodeAt(i));
	return out;
}

async function deck(): Promise<Uint8Array> {
	const { handler, data, createSlide } = await PptxHandler.createBlank();
	const slide = createSlide('Blank');
	slide.addText(FIRST, { x: 60, y: 60, width: 800, height: 60 });
	slide.addText(SECOND, { x: 60, y: 160, width: 800, height: 60 });
	data.slides.push(slide.build());
	return handler.save(data.slides);
}

/** The same deck with the first slide stored in the given XML encoding. */
async function withSlideEncoding(
	source: Uint8Array,
	encoding: 'utf-8' | 'utf-16le' | 'utf-16be' | 'utf-16le-no-bom',
): Promise<{ bytes: Uint8Array; slidePath: string }> {
	const zip = await JSZip.loadAsync(source);
	const slidePath = 'ppt/slides/slide1.xml';
	const xml = await zip.file(slidePath)!.async('string');
	expect(xml).toContain(FIRST);
	if (encoding !== 'utf-8') {
		const declared = xml.replace(/^<\?xml[^>]*\?>\s*/u, '');
		const text = `<?xml version="1.0" encoding="UTF-16" standalone="yes"?>\r\n${declared}`;
		const order = encoding === 'utf-16be' ? 'be' : 'le';
		zip.file(slidePath, utf16(text, order, encoding !== 'utf-16le-no-bom'));
	}
	return { bytes: await zip.generateAsync({ type: 'uint8array' }), slidePath };
}

const asBuffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

describe.each(['utf-16le', 'utf-16be', 'utf-16le-no-bom'] as const)(
	'a slide stored as %s',
	(encoding) => {
		it('loads the same elements as the UTF-8 original', async () => {
			const source = await deck();
			const utf8 = await new PptxHandler().load(
				asBuffer((await withSlideEncoding(source, 'utf-8')).bytes),
			);
			const other = await new PptxHandler().load(
				asBuffer((await withSlideEncoding(source, encoding)).bytes),
			);
			expect(texts(utf8.slides[0])).toEqual([FIRST, SECOND]);
			expect(texts(other.slides[0])).toEqual([FIRST, SECOND]);
			expect(other.slides[0]?.elements.map((e) => [e.x, e.y, e.width, e.height])).toEqual(
				utf8.slides[0]?.elements.map((e) => [e.x, e.y, e.width, e.height]),
			);
		});

		it('keeps both original boxes and the new one after an edit and a save', async () => {
			const { bytes, slidePath } = await withSlideEncoding(await deck(), encoding);
			const handler = new PptxHandler();
			const data = await handler.load(asBuffer(bytes));
			const slide = data.slides[0]!;
			// A text box made the way an editor adds one: built on a scratch slide, then added.
			const scratch = (await PptxHandler.createBlank()).createSlide('Blank');
			scratch.addText(ADDED, { x: 96, y: 480, width: 900, height: 60 });
			const added = scratch.build().elements[0]!;
			slide.elements.push({ ...added, id: 'added-by-test' });
			const saved = await JSZip.loadAsync(await handler.save(data.slides));
			const xml = await saved.file(slidePath)!.async('string');
			expect(xml).not.toMatch(/encoding="UTF-16"/iu);
			expect(XMLValidator.validate(xml)).toBe(true);
			const parsed = new XMLParser({ ignoreAttributes: false }).parse(xml);
			expect(parsed['p:sld']).toBeDefined();
			expect(xml).toContain(FIRST);
			expect(xml).toContain(SECOND);
			expect(xml).toContain(ADDED);
			const reloaded = await new PptxHandler().load(asBuffer(await handler.save(data.slides)));
			expect(texts(reloaded.slides[0])).toEqual([FIRST, SECOND, ADDED]);
		});
	},
);
