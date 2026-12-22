// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import { createDocument, type DocumentModel } from 'ooxml-core/docx';
import { DocxEditorElement, registerDocxEditor } from './index';
import { canEditDesign } from './design-ribbon-controls';
import type { EditorCore } from './editor-core';
import { createFormattingRestrictionsDialog } from './formatting-restrictions-dialog';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

describe('Formatting restrictions settings', () => {
	it('locks the unchecked styles and the theme', () => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.documentModel = createDocument();
		document.body.append(editor);
		const { core } = editor as unknown as { core: EditorCore };
		const dialog = createFormattingRestrictionsDialog({
			view: () => core.view,
			model: () => core.model,
			canEdit: () => true,
			store: (changes) => {
				core.model = { ...core.model, ...changes };
			},
		});
		document.body.append(dialog.element);
		dialog.open();
		const box = (name: string) =>
			dialog.element.querySelector<HTMLInputElement>(`input[aria-label="${name}"]`)!;
		box('Normal').click();
		box('Block theme or scheme switching').click();
		box('Block Quick Style Set switching').click();
		[...dialog.element.querySelectorAll('button')].find((b) => b.textContent === 'OK')!.click();
		const model: DocumentModel = core.model;
		expect(model.paragraphStyles!.styles.Normal!.locked).toBe(true);
		expect(model.styleLockTheme).toBe(true);
		expect(model.styleLockQFSet).toBe(true);
		expect(canEditDesign(core, 'colors')).toBe(false);
		expect(canEditDesign(core, 'spacing')).toBe(true);
		dialog.open();
		expect(box('Normal').checked).toBe(false);
		expect(box('Block Quick Style Set switching').checked).toBe(true);
	});
});
