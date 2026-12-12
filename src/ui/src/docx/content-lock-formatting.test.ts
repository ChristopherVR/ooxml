// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';
import JSZip from 'jszip';
import type { EditorView } from 'prosemirror-view';
import { loadDocx, type Paragraph } from 'ooxml-core/docx';
import { registerDocxEditor, type DocxEditorElement } from './index';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;

/** `A «Value» B`, the middle word in a plain text control whose content is locked. */
async function mount() {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t xml:space="preserve">A </w:t></w:r><w:sdt><w:sdtPr><w:id w:val="1"/><w:lock w:val="sdtContentLocked"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Value</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t xml:space="preserve"> B</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = model;
	document.body.append(editor);
	return editor;
}

/** The editor range of the control's text `Value`. */
function value(editor: DocxEditorElement): { from: number; to: number } {
	let from = -1;
	viewOf(editor).state.doc.descendants((node, pos) => {
		if (from < 0 && node.isText && node.text === 'Value') from = pos;
		return from < 0;
	});
	return { from, to: from + 5 };
}

const valueRun = (editor: DocxEditorElement) =>
	(editor.documentModel!.blocks[0] as Paragraph).runs.find((run) => run.text === 'Value');

it('formats the text of a content-locked control only with contentLockAllowsFormatting', async () => {
	for (const allowed of [false, true]) {
		const editor = await mount();
		expect(editor.contentLockAllowsFormatting).toBe(false);
		editor.contentLockAllowsFormatting = allowed;
		const view = viewOf(editor);
		const { from, to } = value(editor);
		view.dispatch(view.state.tr.addMark(from, to, view.state.schema.marks.bold!.create()));
		expect(Boolean(valueRun(editor)?.bold)).toBe(allowed);
		expect(valueRun(editor)?.contentControl?.lock).toBe('sdtContentLocked');
		editor.remove();
	}
});

it('keeps refusing typing and deleting in a content-locked control with the option', async () => {
	const editor = await mount();
	editor.contentLockAllowsFormatting = true;
	const view = viewOf(editor);
	const { from, to } = value(editor);
	view.dispatch(view.state.tr.insertText('x', from + 2));
	view.dispatch(view.state.tr.delete(from + 1, to - 1));
	view.dispatch(view.state.tr.split(from + 2));
	expect(view.state.doc.textContent).toBe('A Value B');
	expect(view.state.doc.childCount).toBe(1);
});
