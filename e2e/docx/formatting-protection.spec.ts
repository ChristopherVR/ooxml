import { expect, test, type Page } from '@playwright/test';
import type { EditorView } from 'prosemirror-view';
import { newDocument } from './helpers';

// "Limit formatting to a selection of styles": a protected document disables the formatting
// commands, ignores their shortcuts and still takes typing.
const editor = (page: Page) => page.locator('docx-editor');
const state = (page: Page) =>
	editor(page).evaluate((element) => {
		const { doc } = (element as unknown as { view: EditorView }).view.state;
		let bold = false;
		doc.descendants((node) => {
			if (node.marks.some((mark) => mark.type.name === 'bold')) bold = true;
		});
		return { text: doc.textContent, bold };
	});

test('formatting protection disables Bold and its shortcut but not typing', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	await editor(page).evaluate((element) => {
		const host = element as unknown as { documentModel: Record<string, unknown> };
		const model = host.documentModel;
		model.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'hello' }] }];
		model.protection = { edit: 'none', enforced: true, formatting: true };
		host.documentModel = model;
	});
	await expect.poll(async () => (await state(page)).text).toBe('hello');

	const bold = editor(page).getByRole('button', { name: 'Bold', exact: true });
	await expect(bold).toBeDisabled();
	await expect(bold).toHaveAttribute('title', /restricted by document protection/);

	await editor(page).locator('.ProseMirror').click();
	await page.keyboard.press('Control+A');
	await page.keyboard.press('Control+B');
	await page.keyboard.press('End');
	await page.keyboard.type(' world');
	await expect.poll(async () => (await state(page)).text).toContain('world');
	expect((await state(page)).bold).toBe(false);
	expect(errors).toEqual([]);

	await editor(page).evaluate((element) => {
		const host = element as unknown as { documentModel: Record<string, unknown> };
		const model = host.documentModel;
		model.protection = undefined;
		host.documentModel = model;
	});
	await expect(bold).toBeEnabled();
});
