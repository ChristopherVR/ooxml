import { afterEach, expect, it, vi } from 'vitest';
import { demoDocument } from 'ooxml-core/visio/ui';
import type { PdfExportOptions } from './viewer-pdf';
import { mountViewer } from './binding';

const exported = vi.hoisted(() => [] as PdfExportOptions[]);
vi.mock('./viewer-pdf', async (importOriginal) => ({
	...(await importOriginal<typeof import('./viewer-pdf')>()),
	exportDocumentPdfDetailed: async (_doc: Document, _model: unknown, options: PdfExportOptions) => {
		exported.push(options);
		return { blob: new Blob(['%PDF']), pages: [], embeddedFonts: [], refusedFonts: [] };
	},
}));

class StubFace {
	status = 'loaded';
	constructor(readonly family: string) {}
	load(): Promise<this> {
		return Promise.resolve(this);
	}
}

afterEach(() => {
	delete (document as { fonts?: unknown }).fonts;
	vi.unstubAllGlobals();
	document.body.replaceChildren();
});

it('gives File > Export > PDF the byte entries of fonts, ahead of the pdfFonts alias', async () => {
	vi.stubGlobal('FontFace', StubFace);
	const faces = new Set<unknown>();
	const set = Object.assign(new EventTarget(), {
		add: (face: unknown) => faces.add(face),
		delete: (face: unknown) => faces.delete(face),
		has: (face: unknown) => faces.has(face),
	});
	Object.defineProperty(document, 'fonts', { configurable: true, value: set });
	const data = new Uint8Array([0, 1, 0, 0]);
	const host = document.body.appendChild(document.createElement('div'));
	const viewer = mountViewer(host, {
		document: demoDocument,
		fonts: [{ family: 'Acme', data }, new StubFace('Face') as unknown as FontFace],
	});
	const legacy = { family: 'Legacy', data: new Uint8Array([0, 1, 0, 0]) };
	viewer.element.pdfFonts = [legacy, { family: 'Acme', data: new Uint8Array([9]) }];
	viewer.element
		.shadowRoot!.querySelector<HTMLButtonElement>('[data-backstage-action="export-pdf"]')!
		.click();
	await vi.waitFor(() => expect(exported).toHaveLength(1));
	expect(exported[0]!.fonts).toEqual([{ family: 'Acme', data }, legacy]);
	viewer.destroy();
});
