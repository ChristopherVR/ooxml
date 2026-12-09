// @vitest-environment jsdom
import { loadDocx, listRevisions, type DocumentModel } from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { docx } from '../../../core/docx/test-support/compare-docs';
import { DocxEditorElement, registerDocxEditor, type WordCustomization } from './index';
import { resolveWordCustomization } from './customization';
import { revisionRuleAllows, revisionRuleFilter } from './revision-policy';

registerDocxEditor();

const D = 'w:date="2026-12-07T10:00:00Z"';
/** Bold by Ann, an insertion by Ben, then an insertion by Ann. */
async function mixedChanges(): Promise<DocumentModel> {
	const bytes = await docx(
		`<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="1" w:author="Ann" ${D}><w:rPr/></w:rPrChange></w:rPr><w:t xml:space="preserve">Bold </w:t></w:r>` +
			`<w:ins w:id="2" w:author="Ben" ${D}><w:r><w:t xml:space="preserve">added </w:t></w:r></w:ins>` +
			`<w:ins w:id="3" w:author="Ann" ${D}><w:r><w:t>more</w:t></w:r></w:ins></w:p>`,
	);
	return (await loadDocx(bytes)).model;
}
async function mount(customization: WordCustomization): Promise<DocxEditorElement> {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.reviewAuthor = 'Ann';
	editor.customization = customization;
	editor.documentModel = await mixedChanges();
	document.body.append(editor);
	return editor;
}
const root = (editor: DocxEditorElement) => editor.shadowRoot!;
const button = (editor: DocxEditorElement, label: string) =>
	root(editor).querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`)!;
/** Runs a ribbon control even when it is disabled, as another route (key tips, Tell me) would. */
function force(editor: DocxEditorElement, label: string): void {
	const control = button(editor, label);
	control.disabled = false;
	control.click();
}
function choose(editor: DocxEditorElement, label: string, value: string): void {
	const select = root(editor).querySelector<HTMLSelectElement>(`select[aria-label="${label}"]`)!;
	select.value = value;
	select.dispatchEvent(new Event('change', { bubbles: true }));
}
function caretIn(editor: DocxEditorElement, text: string): void {
	const view = (editor as unknown as { view: EditorView }).view;
	let caret = -1;
	view.state.doc.descendants((node, pos) => {
		if (caret < 0 && node.isText && node.text?.includes(text)) caret = pos + 1;
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, caret)));
}
const authors = (editor: DocxEditorElement) =>
	listRevisions(editor.documentModel!).map((entry) => entry.author);

describe('customization.revisions', () => {
	afterEach(() => document.body.replaceChildren());

	it('defaults to everyone and narrows bulk filters to the current author for own', () => {
		expect(resolveWordCustomization().revisions).toEqual({ accept: 'any', reject: 'any' });
		expect(resolveWordCustomization({ revisions: { reject: 'own' } }).revisions).toEqual({
			accept: 'any',
			reject: 'own',
		});
		expect(revisionRuleAllows('any', 'Ben', 'Ann')).toBe(true);
		expect(revisionRuleAllows('own', 'Ann', 'Ann')).toBe(true);
		expect(revisionRuleAllows('own', 'Ben', 'Ann')).toBe(false);
		expect(revisionRuleAllows('own', undefined, 'Ann')).toBe(false);
		expect(revisionRuleAllows('none', 'Ann', 'Ann')).toBe(false);
		expect(revisionRuleFilter('any', { formatting: true }, 'Ann')).toEqual({ formatting: true });
		expect(revisionRuleFilter('own', { formatting: true }, 'Ann')).toEqual({
			formatting: true,
			authors: ['Ann'],
		});
		expect(revisionRuleFilter('own', { authors: ['Ben'] }, 'Ann')).toEqual({ authors: [] });
		expect(revisionRuleFilter('none', {}, 'Ann')).toBeUndefined();
	});

	it('own: Reject all takes back only the reviewer’s own suggestions', async () => {
		const editor = await mount({ revisions: { accept: 'own', reject: 'own' } });
		expect(button(editor, 'Reject all').disabled).toBe(false);
		button(editor, 'Reject all').click();
		expect(authors(editor)).toEqual(['Ben']);
		expect(JSON.stringify(editor.documentModel!.blocks[0])).not.toContain('more');
	});

	it('own: Accept and Reject refuse someone else’s change at the caret', async () => {
		const editor = await mount({ revisions: { accept: 'own', reject: 'own' } });
		caretIn(editor, 'added');
		expect(button(editor, 'Accept').disabled).toBe(true);
		expect(button(editor, 'Reject').disabled).toBe(true);
		force(editor, 'Reject');
		force(editor, 'Accept');
		expect(authors(editor)).toEqual(['Ann', 'Ben', 'Ann']);
		caretIn(editor, 'more');
		expect(button(editor, 'Reject').disabled).toBe(false);
		button(editor, 'Reject').click();
		expect(authors(editor)).toEqual(['Ann', 'Ben']);
	});

	it('own: the Accept and Reject menus keep to the reviewer’s changes', async () => {
		const editor = await mount({ revisions: { accept: 'own', reject: 'own' } });
		choose(editor, 'Accept options', 'acceptShown');
		expect(authors(editor)).toEqual(['Ben']);
	});

	it('none: every Accept and Reject path is off, Previous and Next still move', async () => {
		const editor = await mount({ revisions: { accept: 'none', reject: 'none' } });
		for (const label of ['Accept all', 'Reject all', 'Accept options', 'Reject options'])
			expect(
				root(editor).querySelector<HTMLButtonElement>(`[aria-label="${label}"]`)!.disabled,
			).toBe(true);
		expect(button(editor, 'Next change').disabled).toBe(false);
		caretIn(editor, 'more');
		force(editor, 'Accept');
		force(editor, 'Reject all');
		force(editor, 'Accept all');
		choose(editor, 'Reject options', 'rejectFormatting');
		expect(authors(editor)).toEqual(['Ann', 'Ben', 'Ann']);
	});

	it('updates Accept and Reject when the host changes the policy', async () => {
		const editor = await mount({});
		caretIn(editor, 'added');
		expect(button(editor, 'Accept').disabled).toBe(false);
		editor.customization = { revisions: { accept: 'own' } };
		expect(button(editor, 'Accept').disabled).toBe(true);
		expect(button(editor, 'Reject').disabled).toBe(false);
	});

	it('any (unset) still resolves everyone’s changes', async () => {
		const editor = await mount({});
		caretIn(editor, 'added');
		button(editor, 'Accept').click();
		expect(authors(editor)).toEqual(['Ann', 'Ann']);
		button(editor, 'Reject all').click();
		expect(authors(editor)).toEqual([]);
	});
});
