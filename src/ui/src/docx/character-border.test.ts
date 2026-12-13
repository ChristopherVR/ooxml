// @vitest-environment jsdom
import JSZip from 'jszip';
import { createDocument, loadDocx, type DocumentModel, type Paragraph } from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { undo } from 'prosemirror-history';
import { afterEach, describe, expect, it } from 'vitest';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();

function mount(model: DocumentModel): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = model;
	document.body.append(editor);
	return editor;
}
const view = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;
const button = (editor: DocxEditorElement) =>
	editor.shadowRoot!.querySelector<HTMLButtonElement>(
		'.dve-ribbon [aria-label="Character border"]',
	)!;
const runs = (editor: DocxEditorElement) => (editor.documentModel!.blocks[0] as Paragraph).runs;
function select(editor: DocxEditorElement, from: number, to: number): void {
	const pm = view(editor);
	pm.dispatch(pm.state.tr.setSelection(TextSelection.create(pm.state.doc, from, to)));
}
function plain(text = 'Boxed word'): DocumentModel {
	const model = createDocument();
	model.blocks = [{ type: 'paragraph', id: 'p', runs: [{ text }] }];
	return model;
}

describe('Home > Character Border in Word', () => {
	afterEach(() => document.body.replaceChildren());

	it('boxes the selection in Word’s half-point line, saves it, and takes it off again', async () => {
		const editor = mount(plain());
		select(editor, 1, 6);
		expect(button(editor).getAttribute('aria-pressed')).toBe('false');
		button(editor).click();
		expect(runs(editor)).toMatchObject([
			{ text: 'Boxed', textBorder: { style: 'single', sizeEighthPoints: 4, spacePoints: 0 } },
			{ text: ' word' },
		]);
		expect(runs(editor)[1]!.textBorder).toBeUndefined();
		expect(button(editor).getAttribute('aria-pressed')).toBe('true');
		const span = view(editor).dom.querySelector<HTMLElement>('[style*="border"]');
		expect(span?.textContent).toBe('Boxed');

		const bytes = await editor.saveBytes();
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toContain('<w:bdr w:val="single" w:sz="4" w:space="0" w:color="auto"/>');
		const reopened = (await loadDocx(bytes)).model.blocks[0] as Paragraph;
		expect(reopened.runs[0]).toMatchObject({ text: 'Boxed', textBorder: { style: 'single' } });

		select(editor, 1, 6);
		button(editor).click();
		expect(runs(editor).every((run) => run.textBorder === undefined)).toBe(true);
		expect(button(editor).getAttribute('aria-pressed')).toBe('false');
	});

	it('boxes the whole of a partly boxed selection, and undoes in one step', () => {
		const editor = mount(plain());
		select(editor, 1, 6);
		button(editor).click();
		select(editor, 1, 11);
		expect(button(editor).getAttribute('aria-pressed')).toBe('false');
		button(editor).click();
		expect(runs(editor)).toMatchObject([{ text: 'Boxed word', textBorder: { style: 'single' } }]);
		const pm = view(editor);
		undo(pm.state, pm.dispatch);
		expect(runs(editor)[1]!.textBorder).toBeUndefined();
	});

	it('switches off a border that comes from a character style with w:val="none"', () => {
		const model = plain();
		model.characterStyles = {
			docDefaults: {},
			warnings: [],
			styles: {
				Boxed: {
					type: 'character',
					name: 'Boxed',
					formatting: { textBorder: { style: 'single', sizeEighthPoints: 4 } },
				},
			},
		} as unknown as NonNullable<DocumentModel['characterStyles']>;
		(model.blocks[0] as Paragraph).runs[0]!.style = 'Boxed';
		const editor = mount(model);
		select(editor, 1, 6);
		expect(button(editor).getAttribute('aria-pressed')).toBe('true');
		button(editor).click();
		expect(runs(editor)[0]).toMatchObject({ text: 'Boxed', textBorder: { style: 'none' } });
		expect(button(editor).getAttribute('aria-pressed')).toBe('false');
	});
});
