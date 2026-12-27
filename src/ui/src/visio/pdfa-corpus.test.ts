import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { delimiter, join } from 'node:path';
import { expect, it, vi } from 'vitest';
import { corpusFonts } from '../../../core/docx/pdf-export/__fixtures__/pdfa-corpus';
import { exportDocumentPdfDetailed } from './viewer-pdf';
import { visioPdfACorpus } from './__fixtures__/pdfa-corpus';

// jsdom paints no pictures: the picture of a page is a real JPEG of something else.
vi.mock('./viewer-export', () => ({
	rasterizePage: async () => {
		const bytes = new Uint8Array(
			readFileSync(
				join(
					import.meta.dirname,
					'../../../core/docx/load/__fixtures__/legacy-doc/objects-input-b.jpg',
				),
			),
		);
		// The frame header (SOF) holds the size.
		let at = 2;
		while (bytes[at + 1]! < 0xc0 || bytes[at + 1]! > 0xc3)
			at += 2 + bytes[at + 2]! * 256 + bytes[at + 3]!;
		return {
			height: bytes[at + 5]! * 256 + bytes[at + 6]!,
			width: bytes[at + 7]! * 256 + bytes[at + 8]!,
			toBlob: (done: (blob: Blob) => void) => done(new Blob([bytes])),
		};
	},
}));

// `scripts/checks/pdfa-validate.mjs` sets PDFA_CORPUS_DIR (where to write the files) and PDFA_FONTS
// (font files to embed instead of the synthetic one) and runs veraPDF on the result.
const folder = process.env.PDFA_CORPUS_DIR;
const fontFiles = (process.env.PDFA_FONTS ?? '').split(delimiter).filter(Boolean);
const latin1 = (bytes: Uint8Array) => Buffer.from(bytes).toString('latin1');

it('exports every drawing of the corpus as a conformant PDF/A file', async () => {
	const fonts = corpusFonts(fontFiles);
	if (folder) mkdirSync(folder, { recursive: true });
	for (const { name, model } of visioPdfACorpus('Arial')) {
		const { blob, ...report } = await exportDocumentPdfDetailed(document, model, {
			pdfA: true,
			fonts,
		});
		const bytes = new Uint8Array(await blob.arrayBuffer());
		if (folder) {
			writeFileSync(join(folder, `${name}.pdf`), bytes);
			writeFileSync(join(folder, `${name}.report.json`), JSON.stringify(report, null, 2));
		}
		expect({ name, pdfA: report.pdfA }).toEqual({
			name,
			pdfA: { conformant: true, oversized: [] },
		});
		// The blurred reflection of text needs a canvas, which jsdom has none of.
		const degraded = name === 'visio-shapes' ? [expect.stringContaining('are simplified')] : [];
		expect(report.pages, name).toMatchObject([
			{ mode: name === 'visio-picture-page' ? 'picture' : 'vector', degraded },
		]);
		const raw = latin1(bytes);
		expect(raw).toContain('<pdfaid:conformance>U</pdfaid:conformance>');
		expect(raw, name).not.toMatch(/\/Subtype \/Type1\b/);
	}
});
