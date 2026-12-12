// @vitest-environment jsdom
import { undo, redo } from 'prosemirror-history';
import type { EditorView } from 'prosemirror-view';
import { TextSelection } from 'prosemirror-state';
import { createDocument, ensureListDefinition, loadDocx } from 'ooxml-core/docx';
import { afterEach, beforeEach, expect, it } from 'vitest';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();
const initialExecCommand = Object.getOwnPropertyDescriptor(document, 'execCommand');
beforeEach(() => {
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
});
afterEach(() => {
	document.body.replaceChildren();
	if (initialExecCommand) Object.defineProperty(document, 'execCommand', initialExecCommand);
	else Reflect.deleteProperty(document, 'execCommand');
});

it('applies enabled latent Normal Indent from the ribbon and saves it', async () => {
	const model = createDocument();
	model.blocks[0] = { type: 'paragraph', id: 'sample', runs: [{ text: 'Sample' }] };
	model.latentStyles = {
		defaults: { semiHidden: true },
		exceptions: [{ name: 'Normal Indent', semiHidden: false, unhideWhenUsed: true }],
	};
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = model;
	document.body.append(editor);
	const paragraphStyles =
		editor.shadowRoot!.querySelector<HTMLSelectElement>('[data-paragraph-styles]')!;
	const option = [...paragraphStyles.options].find(({ value }) => value === 'NormalIndent');
	expect(option?.textContent).toBe('Normal Indent');
	paragraphStyles.value = 'NormalIndent';
	paragraphStyles.dispatchEvent(new Event('change', { bubbles: true }));
	expect(editor.shadowRoot!.querySelector('.ProseMirror p')?.getAttribute('style')).toContain(
		'48px',
	);

	const reopened = await loadDocx(await editor.saveBytes());
	expect(reopened.model.blocks[0]).toMatchObject({ type: 'paragraph', style: 'NormalIndent' });
	expect(reopened.model.paragraphStyles?.styles.NormalIndent?.basedOn).toBe('Normal');
});

it('applies List Number with an independent marker and retains its definition through history', async () => {
	const model = createDocument();
	const existing = ensureListDefinition(undefined, 'bullet');
	model.numberingCatalog = existing.catalog;
	model.blocks = [
		{
			type: 'paragraph',
			id: 'existing',
			runs: [{ text: 'Existing' }],
			numbering: { numId: existing.numId, level: 0 },
		},
		{ type: 'paragraph', id: 'sample', runs: [{ text: 'Sample' }] },
	];
	model.latentStyles = {
		defaults: { semiHidden: true },
		exceptions: [{ name: 'List Number', semiHidden: false, unhideWhenUsed: true }],
	};
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = model;
	document.body.append(editor);
	const pm = (editor as unknown as { view: EditorView }).view;
	pm.dispatch(
		pm.state.tr.setSelection(
			TextSelection.create(pm.state.doc, pm.state.doc.child(0).nodeSize + 1),
		),
	);
	const select = editor.shadowRoot!.querySelector<HTMLSelectElement>('[data-paragraph-styles]')!;
	const label = () =>
		editor.shadowRoot!.querySelectorAll<HTMLElement>('.ProseMirror p')[1]?.dataset.listLabel;
	expect([...select.options].find(({ value }) => value === 'ListNumber')?.textContent).toBe(
		'List Number',
	);
	select.value = 'ListNumber';
	select.dispatchEvent(new Event('change', { bubbles: true }));
	expect(label()).toBe('1.\t');
	expect(undo(pm.state, pm.dispatch)).toBe(true);
	expect(label() ?? '').toBe('');
	const undone = await loadDocx(await editor.saveBytes());
	expect(undone.model.paragraphStyles?.styles.ListNumber?.numbering?.numId).toBe(2);
	expect(undone.model.blocks[1]).not.toHaveProperty('style', 'ListNumber');
	expect(redo(pm.state, pm.dispatch)).toBe(true);
	expect(label()).toBe('1.\t');
	const reopened = await loadDocx(await editor.saveBytes());
	expect(reopened.model.blocks[0]).toMatchObject({ type: 'paragraph', numbering: { numId: 1 } });
	expect(reopened.model.blocks[1]).toMatchObject({ type: 'paragraph', style: 'ListNumber' });
	expect(reopened.model.numberingCatalog?.abstractNums['0']?.levels[0]?.numFmt).toBe('bullet');
	expect(reopened.model.numberingCatalog?.abstractNums['1']).toMatchObject({
		singleLevel: true,
		levels: { 0: { numFmt: 'decimal', paragraphStyleId: 'ListNumber', tabStopTwips: 360 } },
	});
});
