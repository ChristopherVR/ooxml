// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import type { DocxPdfOptions } from 'ooxml-core/docx/pdf-export';
import { DocxEditorElement, registerDocxEditor } from '../index';

const exportDocxPdf = vi.hoisted(() =>
	vi.fn(async (_model: unknown, _options: DocxPdfOptions) => ({
		bytes: new Uint8Array(),
		blob: new Blob(),
	})),
);
vi.mock('./export-pdf-entry', () => ({ exportDocxPdf }));

registerDocxEditor();

class LoadedFace {
	status = 'loaded';
	constructor(readonly family: string) {}
	load = () => Promise.resolve(this);
}

describe('<docx-editor> PDF export defaults', () => {
	afterEach(() => {
		document.body.replaceChildren();
		vi.unstubAllGlobals();
		exportDocxPdf.mockClear();
	});

	it('uses the editor field settings unless a PDF export overrides them', async () => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.locale = 'es-MX';
		editor.clockDefaults = { time: 'HH:mm' };
		document.body.append(editor);
		await editor.exportPdf();
		expect(exportDocxPdf.mock.calls[0]![1]).toMatchObject({
			pageReferenceLanguage: 'es',
			clockDefaults: { time: 'HH:mm' },
		});
		const options = { pageReferenceLanguage: 'it', clockDefaults: { date: 'd/M/yyyy' } };
		await editor.exportPdf(options);
		expect(exportDocxPdf.mock.calls[1]![1]).toMatchObject(options);
		expect(editor.clockDefaults).toEqual({ time: 'HH:mm' });
	});

	it('embeds the host fonts the editor measured with; an explicit list wins', async () => {
		vi.stubGlobal('FontFace', LoadedFace);
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		const host = { family: 'Acme Sans', data: new Uint8Array([0, 1, 0, 0]), bold: true };
		editor.fonts = [host, new LoadedFace('Face only') as unknown as FontFace];
		await editor.exportPdf();
		expect(exportDocxPdf.mock.calls[0]![1].fonts).toEqual([host]);

		const explicit = { family: 'Acme Sans', data: new Uint8Array([0, 1, 0, 1]), bold: true };
		await editor.exportPdf({ fonts: [explicit] });
		expect(exportDocxPdf.mock.calls[1]![1].fonts).toEqual([explicit]);
	});
});
