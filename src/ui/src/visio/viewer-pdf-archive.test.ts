import { expect, it, vi } from 'vitest';
import type { VisioDocument } from 'ooxml-core/visio';
import { PdfVectorPage } from 'ooxml-core/pdf/write';
import { demoDocument } from 'ooxml-core/visio/ui';
import { syntheticTrueType } from '../../../core/text/truetype/test-support/synthetic-truetype';
import { exportDocumentPdfDetailed } from './viewer-pdf';

// jsdom draws no pictures: the page picture is a stand-in of the right shape.
vi.mock('./viewer-export', () => ({
	rasterizePage: async () => ({
		width: 4,
		height: 3,
		toBlob: (done: (blob: Blob) => void) => done(new Blob([new Uint8Array([0xff, 0xd8])])),
	}),
}));

/** A font with every printable ASCII character. */
const data = syntheticTrueType(
	Array.from({ length: 94 }, (_, index) => index + 0x21)
		.filter((code) => code !== 0x41 && code !== 0x42)
		.map((code) => [code, 1] as [number, number]),
);
const scene = (family = 'Acme'): VisioDocument => {
	const model = structuredClone(demoDocument);
	for (const page of model.pages)
		for (const shape of page.shapes) {
			shape.text.plainText = shape.text.plainText.replace(/[^\x20-\x7e\n]/g, '-');
			shape.text.fontFamily = family;
		}
	return model;
};
const written = async (model: VisioDocument, options = {}) => {
	const result = await exportDocumentPdfDetailed(document, model, { pdfA: true, ...options });
	return {
		...result,
		text: String.fromCharCode(...new Uint8Array(await result.blob.arrayBuffer())),
	};
};

it('declares PDF/A-2u when a supplied font covers the text', async () => {
	const { pages, pdfA, text } = await written(scene(), { fonts: [{ family: 'Acme', data }] });
	expect(pdfA).toEqual({ conformant: true, oversized: [] });
	expect(pages.map((page) => page.mode)).toEqual(['vector', 'vector']);
	expect(text.startsWith('%PDF-1.7')).toBe(true);
	expect(text).toContain('<pdfaid:part>2</pdfaid:part><pdfaid:conformance>U</pdfaid:conformance>');
	expect(text).toContain('/S /GTS_PDFA1');
	expect(text).toMatch(/\/ID \[<[0-9A-F]{32}>/);
	// No font is left to the reader's own copy.
	expect(text).not.toContain('/Subtype /Type1');
});

it('names the typefaces a supplied font replaces', async () => {
	const { pages, pdfA } = await written(scene('Rare Sans'), {
		fonts: [{ family: 'Acme', data }],
	});
	expect(pdfA?.conformant).toBe(true);
	expect(pages[0]!.mode).toBe('vector');
	expect(pages[0]!.degraded.join(' ')).toMatch(/Text in .*Rare Sans.* uses a supplied font/);
});

it('draws a page as a picture when no supplied font covers its text', async () => {
	const { pages, pdfA, text } = await written(scene());
	expect(pdfA?.conformant).toBe(true);
	expect(pages.map((page) => page.mode)).toEqual(['picture', 'picture']);
	expect(pages[0]!.fallback).toEqual([
		'PDF/A needs every font embedded, and no supplied font covers all of its text',
	]);
	// Only the text layer's glyphless font: the words of the page stay selectable over its picture.
	expect(text.match(/\/BaseFont \/\S+/g)!.every((name) => name.endsWith('TextLayer'))).toBe(true);
});

it('keeps the text of a picture page selectable', async () => {
	const model = scene();
	model.pages[0]!.shapes[0]!.text.plainText = '\u4E2D\u6587';
	const layer = vi.spyOn(PdfVectorPage.prototype, 'embeddedText');
	try {
		const { pages, embeddedFonts } = await written(model, { pdfA: false });
		expect(pages[0]!.mode).toBe('picture');
		const words = layer.mock.calls.map(([font, , , , text, spacing]) => {
			expect([font.family, spacing?.invisible]).toEqual(['TextLayer', true]);
			return text;
		});
		expect(words).toContain('\u4E2D\u6587');
		expect(words).toContain('Review and release');
		// The layer is not a font the host supplied.
		expect(embeddedFonts).toEqual([]);
	} finally {
		layer.mockRestore();
	}
});

it('makes no claim for a page larger than PDF/A allows', async () => {
	const model = scene();
	model.pages[0]!.width = 201;
	const { pdfA, text } = await written(model, { fonts: [{ family: 'Acme', data }] });
	expect(pdfA).toEqual({ conformant: false, oversized: [model.pages[0]!.name] });
	expect(text).not.toContain('pdfaid');
	expect(text).toContain('/MediaBox [0 0 14472 ');
});

it('leaves an ordinary export as it was', async () => {
	const { pdfA, text } = await written(scene(), { pdfA: false });
	expect(pdfA).toBeUndefined();
	expect(text.startsWith('%PDF-1.4')).toBe(true);
	expect(text).toContain('/BaseFont /Helvetica');
});

it('paints no effects for a page that becomes a picture', async () => {
	const canvas = vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(null);
	const model = scene();
	for (const page of model.pages)
		for (const shape of page.shapes)
			shape.style.glow = { color: '#ff0000', size: 0.1, opacity: 1 } as never;
	const { pages } = await written(model);
	expect(pages.map((page) => page.mode)).toEqual(['picture', 'picture']);
	expect(canvas).not.toHaveBeenCalled();
	await written(model, { fonts: [{ family: 'Acme', data }] });
	expect(canvas).toHaveBeenCalled();
	canvas.mockRestore();
});
