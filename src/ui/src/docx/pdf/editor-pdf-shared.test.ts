// @vitest-environment jsdom
import { createDocument, type Comment, type DocumentModel } from 'ooxml-core/docx';
import { afterEach, expect, it, vi } from 'vitest';
import type { EditorCore } from '../editor-core';
import '../index';
import type { DocxEditorElement } from '../index';

const exportDocxPdf = vi.hoisted(() =>
	vi.fn(async (_model: DocumentModel) => ({ bytes: new Uint8Array(), blob: new Blob() })),
);
vi.mock('./export-pdf-entry', () => ({ exportDocxPdf }));

afterEach(() => {
	document.body.replaceChildren();
	exportDocxPdf.mockClear();
});

it('exports a document that was shared without markup that is not its own', async () => {
	const comment = (id: string): Comment => ({
		id,
		author: 'Ada',
		text: id,
		contentXml: `<${id}/>`,
	});
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editor.documentModel = { ...createDocument(), comments: [comment('own')] };
	editor.startCollaboration({ sessionId: 's', clientId: 'a' });
	const view = (editor as unknown as { core: EditorCore }).core.view!;
	const threads = JSON.stringify([comment('own'), comment('new')]);
	view.dispatch(view.state.tr.setDocAttribute('commentThreads', threads));
	editor.stopCollaboration(true);
	await editor.exportPdf();
	expect(exportDocxPdf.mock.calls[0]![0].comments).toEqual([
		comment('own'),
		{ id: 'new', author: 'Ada', text: 'new' },
	]);
});
