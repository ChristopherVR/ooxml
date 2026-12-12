// @vitest-environment jsdom
import { createDocument, loadDocx } from 'ooxml-core/docx';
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
