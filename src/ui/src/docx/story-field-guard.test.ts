// @vitest-environment jsdom
import { afterEach, expect, it } from 'vitest';
import { createDocument, saveDocx, type DocumentModel, type TextRun } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import { DocxEditorElement } from './index';
import './index';
import { withBlankHeaderFooter } from './header-footer-commands';

let editor: DocxEditorElement | undefined;
afterEach(() => {
	editor?.remove();
	editor = undefined;
});

/** A page number field, as Word writes it in a footer: begin, code, separator, result, end. */
const PAGE: TextRun[] = [
	{ text: 'Page ' },
	{ text: '', fieldChar: 'begin' },
	{ text: '', fieldCode: ' PAGE ' },
	{ text: '', fieldChar: 'separate' },
	{ text: '7' },
	{ text: '', fieldChar: 'end' },
];

async function open() {
	const model = withBlankHeaderFooter(createDocument(), 'footers', () => 'f');
	model.sections![0]!.footers!.default!.blocks = [{ type: 'paragraph', id: 'fp', runs: PAGE }];
	model.blocks = [{ type: 'paragraph', id: 'b', runs: [{ text: 'Body' }] }];
	editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	await editor.load(await saveDocx(model));
	return editor;
}

const footerRuns = (model: DocumentModel) =>
	model.sections![0]!.footers!.default!.blocks.flatMap((block) =>
		block.type === 'paragraph' ? block.runs : [],
	);

it('keeps a footer field whole when an edit would delete only its separator', async () => {
	const element = await open();
	const slot = element.shadowRoot!.querySelector<HTMLElement>('.dve-footer [data-slot="default"]')!;
	slot.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
	const view = (
		element as unknown as { core: { parts: { activeView(): EditorView } } }
	).core.parts.activeView();
	let separator = -1;
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === 'fieldMarker' && node.attrs.kind === 'separate') separator = pos;
	});
	expect(separator).toBeGreaterThan(0);
	view.dispatch(view.state.tr.delete(separator, separator + 1));
	view.dom.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
	expect(footerRuns(element.documentModel!).map((run) => run.fieldChar ?? '')).toEqual(
		PAGE.map((run) => run.fieldChar ?? ''),
	);
});

it('keeps a body field whole when an edit would delete only its separator', async () => {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'b', runs: PAGE }];
	editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	await editor.load(await saveDocx(model));
	const view = (editor as unknown as { view: EditorView }).view;
	let separator = -1;
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === 'fieldMarker' && node.attrs.kind === 'separate') separator = pos;
	});
	view.dispatch(view.state.tr.delete(separator, separator + 1));
	const runs = (editor.documentModel!.blocks[0] as { runs: TextRun[] }).runs;
	expect(runs.map((run) => run.fieldChar ?? '')).toEqual(PAGE.map((run) => run.fieldChar ?? ''));
	// Deleting the whole field is still allowed.
	let begin = -1;
	let end = -1;
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === 'fieldMarker' && node.attrs.kind === 'begin') begin = pos;
		if (node.type.name === 'fieldMarker' && node.attrs.kind === 'end') end = pos + 1;
	});
	view.dispatch(view.state.tr.delete(begin, end));
	expect(
		(editor.documentModel!.blocks[0] as { runs: TextRun[] }).runs.some((run) => run.fieldChar),
	).toBe(false);
});
