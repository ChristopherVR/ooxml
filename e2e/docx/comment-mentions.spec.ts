import { expect, test } from '@playwright/test';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import JSZip from 'jszip';
import { clickInEditor, newDocument } from './helpers';

// `customization` is the object every binding forwards as one prop, so the element is given it here.
for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: @ in a comment offers the host's people and links the one picked`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		const surface = editor.locator('.dve-paper > .ProseMirror');
		await clickInEditor(surface);
		await page.keyboard.type('Reviewed');
		await page.keyboard.press('Control+a');
		await editor.locator('office-ui-ribbon-actions [part="comments"]').click();
		const box = editor.getByRole('textbox', { name: 'New comment', exact: true });
		const list = editor.getByRole('listbox', { name: 'People to mention', exact: true });
		// Without a directory `@` is plain text.
		await box.click();
		await box.pressSequentially('@ad');
		await page.waitForTimeout(300);
		await expect(list).toHaveCount(0);
		await box.fill('');

		await editor.evaluate((element) => {
			(element as HTMLElement & { customization: unknown }).customization = {
				people: {
					search: ({ query }: { query: string }) =>
						[
							{ id: '1', displayName: 'Ada Lovelace', email: 'ada@example.com' },
							{ id: '2', displayName: 'Alan Turing', email: 'alan@example.com' },
						].filter(({ displayName }) => displayName.toLowerCase().startsWith(query)),
				},
			};
		});
		await box.blur();
		await box.click();
		await box.pressSequentially('Ask @a');
		await expect(list.getByRole('option')).toHaveCount(2);
		await page.keyboard.press('ArrowDown');
		await expect(list.getByRole('option').nth(1)).toHaveAttribute('aria-selected', 'true');
		await page.keyboard.press('Enter');
		await expect(box).toHaveValue('Ask @Alan Turing ');
		await expect(list).toBeHidden();
		await editor.getByRole('button', { name: 'Add comment', exact: true }).last().click();
		const link = editor.locator('.dve-comment-thread a');
		await expect(link).toHaveText('@Alan Turing');
		await expect(link).toHaveAttribute('href', 'mailto:alan@example.com');
		const bytes = await editor.evaluate(async (element) =>
			Array.from(await (element as DocxEditorElement).saveBytes()),
		);
		const zip = await JSZip.loadAsync(new Uint8Array(bytes));
		expect(await zip.file('word/comments.xml')!.async('string')).toContain('@Alan Turing');
		expect(await zip.file('word/_rels/comments.xml.rels')!.async('string')).toContain(
			'mailto:alan@example.com',
		);
	});
