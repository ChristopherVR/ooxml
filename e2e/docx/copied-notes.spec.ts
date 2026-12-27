import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { newDocument } from './helpers';
import { savedDocument } from './saved-document';

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: a footnote copied in one document comes with its text into another`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		const body = editor.locator('.dve-paper > .ProseMirror');
		const open = (text: string, note: string) =>
			editor.evaluate(
				(element, [text, note]) => {
					const host = element as DocxEditorElement;
					const line = (id: string, content: string) => ({
						type: 'paragraph' as const,
						id,
						runs: [{ text: content }],
					});
					host.documentModel = {
						...host.documentModel!,
						blocks: [
							{
								...line('p1', text!),
								runs: [
									{ text: text! },
									{ text: '', noteReference: { kind: 'footnote' as const, id: '1' } },
								],
							},
							line('p2', 'End'),
						],
						footnotes: [{ id: '1', blocks: [line('n1', note!)] }],
					};
				},
				[text, note],
			);
		// The events a browser sends for Ctrl+C and Ctrl+V, without the clipboard of the machine.
		const clipboard = (type: 'copy' | 'paste') =>
			body.evaluate((element, type) => {
				const page = window as unknown as { copied: DataTransfer };
				if (type === 'copy') page.copied = new DataTransfer();
				element.dispatchEvent(
					new ClipboardEvent(type, {
						clipboardData: page.copied,
						bubbles: true,
						cancelable: true,
					}),
				);
			}, type);

		await open('Source', 'The note of the source');
		await expect(body).toContainText('Source');
		await body.click();
		await page.keyboard.press('Control+a');
		await clipboard('copy');
		await open('Target', 'The note of the target');
		await expect(body).toContainText('Target');
		await body.click();
		await page.keyboard.press('Control+End');
		await clipboard('paste');
		await expect(body.locator('[data-docx-note-id]')).toHaveText(['1', '2']);

		const { bytes, xml } = await savedDocument(page, 'copied-notes.docx');
		const ids = [...xml.matchAll(/<w:footnoteReference [^>]*w:id="(-?\d+)"/g)].map(([, id]) => id);
		expect(new Set(ids).size).toBe(2);
		const notes = await (await JSZip.loadAsync(bytes)).file('word/footnotes.xml')!.async('string');
		const textOf = (id: string | undefined) =>
			notes.match(new RegExp(`<w:footnote [^>]*w:id="${id}".*?</w:footnote>`, 's'))?.[0];
		expect(textOf(ids[0])).toContain('The note of the target');
		expect(textOf(ids[1])).toContain('The note of the source');
	});
}
