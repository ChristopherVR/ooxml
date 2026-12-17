// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { createDocument, saveDocx } from 'ooxml-core/docx';
import { registerDocxEditor } from './index';
import type { DocxEditorElement } from './component';
import type { DocxDocumentLoadDetail, DocxModeChangeDetail } from './events';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

function model(text = 'Lifecycle text') {
	const document = createDocument();
	document.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text }] }];
	return document;
}

function mounted() {
	const editor = document.createElement('docx-editor');
	editor.documentModel = model();
	document.body.append(editor);
	const view = (editor as unknown as { view: EditorView }).view;
	return { editor, view };
}

function record<T>(editor: DocxEditorElement, name: string): T[] {
	const seen: T[] = [];
	editor.addEventListener(name, (event) => seen.push((event as CustomEvent<T>).detail));
	return seen;
}

describe('<docx-editor> lifecycle', () => {
	it('reports document-load for an assigned model and for loaded bytes', async () => {
		const editor = document.createElement('docx-editor');
		const loads = record<DocxDocumentLoadDetail>(editor, 'document-load');
		const first = model();
		editor.documentModel = first;
		expect(loads).toEqual([{ model: first, fileName: editor.fileName, source: 'model' }]);
		document.body.append(editor);
		await editor.load(await saveDocx(model('From bytes')));
		expect(loads).toHaveLength(2);
		expect(loads[1]?.source).toBe('file');
		expect(loads[1]?.model).toBe(editor.documentModel);
		expect(editor.loading).toBe(false);
	});

	it('does not report document-load for a load that fails', async () => {
		const { editor } = mounted();
		const loads = record<DocxDocumentLoadDetail>(editor, 'document-load');
		await expect(editor.load(new Uint8Array([1, 2, 3]))).rejects.toThrow();
		expect(loads).toEqual([]);
	});

	it('reads and sets the zoom and reports zoom-change once per change', () => {
		const { editor } = mounted();
		const zooms = record<number>(editor, 'zoom-change');
		const start = editor.getZoom();
		expect(editor.setZoom(150)).toBe(true);
		expect(editor.getZoom()).toBe(150);
		expect(editor.setZoom(150)).toBe(true);
		expect(editor.zoomIn()).toBe(true);
		expect(editor.getZoom()).toBe(160);
		expect(editor.zoomOut()).toBe(true);
		expect(editor.setZoom(5000)).toBe(true);
		expect(editor.getZoom()).toBe(200);
		expect(editor.setZoom(Number.NaN)).toBe(false);
		expect(zooms).toEqual([150, 160, 150, 200]);
		expect(start).toBeGreaterThan(0);
	});

	it('switches the editing mode and the view, reporting mode-change and readonly-change', () => {
		const { editor } = mounted();
		const modes = record<DocxModeChangeDetail>(editor, 'mode-change');
		const readOnly = record<{ readOnly: boolean }>(editor, 'readonly-change');
		expect(editor.getMode()).toBe('edit');
		editor.setMode('view');
		expect(editor.getMode()).toBe('view');
		expect(editor.readOnly).toBe(true);
		expect(readOnly.at(-1)?.readOnly).toBe(true);
		expect(modes.at(-1)).toEqual({ mode: 'view', view: editor.getView() });
		editor.setMode('edit');
		expect(editor.getMode()).toBe('edit');
		const before = modes.length;
		expect(editor.setView('draft')).toBe(true);
		expect(editor.getView()).toBe('draft');
		expect(editor.setView('nonsense' as 'draft')).toBe(false);
		if (before > 0) expect(modes.at(-1)).toEqual({ mode: 'edit', view: 'draft' });
	});

	it('undoes and redoes edits, and reports what history allows', () => {
		const { editor, view } = mounted();
		expect(editor.canUndo()).toBe(false);
		expect(editor.undo()).toBe(false);
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1, 4)));
		expect(editor.getToolbarProps().onBold()).toBe(true);
		expect(editor.canUndo()).toBe(true);
		expect(editor.undo()).toBe(true);
		expect(editor.canRedo()).toBe(true);
		expect(editor.redo()).toBe(true);
		editor.setMode('view');
		expect(editor.canUndo()).toBe(false);
		expect(editor.undo()).toBe(false);
	});

	it('gives page numbers without pages outside Print Layout', () => {
		const { editor } = mounted();
		editor.setView('draft');
		expect(editor.getPage()).toBe(1);
		expect(editor.getPageCount()).toBe(1);
		expect(editor.goToPage(3)).toBe(false);
		expect(editor.nextPage()).toBe(false);
		expect(editor.previousPage()).toBe(false);
	});
});
