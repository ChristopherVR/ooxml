// @vitest-environment jsdom
import { afterEach, expect, it, vi } from 'vitest';
import { createDocument, saveDocx } from 'ooxml-core/docx';
import { createWorkbook, saveXlsx } from 'ooxml-core/xlsx';
import type { DocumentRecoveryEntry, DocumentStorage } from 'ooxml-core/embedding';
import type { EditorView } from 'prosemirror-view';
import { ribbonFile } from '../docx/test-support';
import { registerDocxEditor } from '../docx/index';
import { defineXlsxEditor } from '../xlsx/index';
import type { EditorCore } from '../xlsx/editor-core';
import type { OfficeUiOptionsDialog } from '../dialog/options-dialog';

afterEach(() => {
	document.body.replaceChildren();
	for (const product of ['docx', 'xlsx'])
		localStorage.removeItem(`ooxml.${product}.recoveryOptions`);
	vi.useRealTimers();
	vi.restoreAllMocks();
});

const text = 'Recovered edit';
const products = {
	docx: {
		bytes: () => saveDocx(createDocument()),
		create: () => {
			registerDocxEditor();
			const editor = document.createElement('docx-editor');
			const view = () => (editor as unknown as { view: EditorView }).view;
			return {
				editor,
				edit: () => view().dispatch(view().state.tr.insertText(text, 1)),
				content: () => view().state.doc.textContent,
			};
		},
	},
	xlsx: {
		bytes: () => saveXlsx(createWorkbook()),
		create: () => {
			defineXlsxEditor();
			const editor = document.createElement('xlsx-editor');
			const { core } = editor as unknown as { core: EditorCore };
			return {
				editor,
				edit: () => core.session!.setCellInput(0, 0, 0, text),
				content: () => editor.workbook?.sheets[0]?.rows.get(0)?.get(0)?.value,
			};
		},
	},
};

async function showSaveOptions(editor: HTMLElement): Promise<OfficeUiOptionsDialog> {
	const root = editor.shadowRoot!;
	(await ribbonFile(root)).click();
	const backstage = root.querySelector('office-ui-backstage')!;
	backstage
		.shadowRoot!.querySelector<HTMLButtonElement>('[data-backstage-item="options"]')!
		.click();
	const dialog = await vi.waitFor(() => {
		const opened = root.querySelector<OfficeUiOptionsDialog>('office-ui-options-dialog[open]');
		expect(opened).not.toBeNull();
		return opened!;
	});
	dialog.category = 'save';
	await dialog.updateComplete;
	return dialog;
}

for (const [extension, product] of Object.entries(products)) {
	it(`saves and restores a separate ${extension} recovery copy according to File > Options > Save`, async () => {
		vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] });
		let kept: DocumentRecoveryEntry | undefined;
		const save = vi.fn(async () => {});
		const storage: DocumentStorage = {
			save,
			readRecovery: async () => kept,
			writeRecovery: async (entry) => {
				kept = entry;
			},
			clearRecovery: async () => {
				kept = undefined;
			},
		};
		const bytes = await product.bytes();
		const name = `Report.${extension}`;
		const mount = async () => {
			const state = product.create();
			state.editor.storage = storage;
			document.body.append(state.editor);
			await state.editor.load(bytes, name);
			return state;
		};
		const first = await mount();
		const dialog = await showSaveOptions(first.editor);
		const toggle = () =>
			dialog.shadowRoot!.querySelector<HTMLInputElement>('[data-key="autoRecover"] input')!;
		const interval = () =>
			dialog.shadowRoot!.querySelector<HTMLInputElement>('[data-key="autoRecoverMinutes"] input')!;
		const action = (name: string) =>
			dialog.shadowRoot!.querySelector<HTMLButtonElement>(`[data-action="${name}"]`)!.click();
		expect(toggle().checked).toBe(false);
		expect(interval().disabled).toBe(true);
		toggle().click();
		action('cancel');
		first.edit();
		await vi.advanceTimersByTimeAsync(600_000);
		expect(kept).toBeUndefined();
		dialog.show();
		expect(toggle().checked).toBe(false);
		toggle().click();
		interval().value = '2';
		interval().dispatchEvent(new Event('change', { bubbles: true }));
		action('ok');
		await vi.advanceTimersByTimeAsync(119_999);
		expect(kept).toBeUndefined();
		await vi.advanceTimersByTimeAsync(1);
		await vi.waitFor(() => expect(kept?.id).toBe(name));
		expect(first.editor.dirty).toBe(true);
		expect(save).not.toHaveBeenCalled();
		first.editor.remove();
		const reopened = await mount();
		const root = reopened.editor.shadowRoot!;
		await vi.waitFor(() => expect(root.querySelector('.recover-dialog[open]')).not.toBeNull());
		root
			.querySelector('[command="recover-restore"]')!
			.dispatchEvent(new CustomEvent('office-command'));
		await vi.waitFor(() => expect(reopened.content()).toBe(text));
		expect(reopened.editor.dirty).toBe(true);
		// The host acknowledges a successful explicit save.
		reopened.editor.markClean();
		await vi.waitFor(() => expect(kept).toBeUndefined());
	});
}
