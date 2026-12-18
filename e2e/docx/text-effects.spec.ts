import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { loadDocx } from '../../viewers/docx/packages/core/src/index';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { dialogByHeading, newDocument, reveal, saveButton } from './helpers';

for (const framework of ['vanilla', 'react']) {
	test(`${framework}: Text Effects and Typography applies a preset by keyboard, undoes and exports it`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		await editor.evaluate((element) => {
			const host = element as DocxEditorElement;
			host.documentModel = {
				...host.documentModel!,
				blocks: [{ type: 'paragraph', id: 'p', runs: [{ text: 'Effect 2026' }] }],
			};
		});
		const body = editor.locator('.dve-paper > .ProseMirror');
		await body.click();
		await page.keyboard.press('Control+a');
		const open = editor.getByRole('button', { name: 'Text effects and typography', exact: true });
		await reveal(editor, open);
		await open.click();
		const dialog = dialogByHeading(editor, 'Text effects and typography');
		await expect(dialog).toBeVisible();
		await expect(dialog.getByText('every effect in Print Layout and PDF export')).toBeVisible();
		const preset = dialog.getByRole('button', { name: 'Glow', exact: true });
		await preset.focus();
		await page.keyboard.press('Enter');
		await expect(preset).toHaveAttribute('aria-pressed', 'true');
		await dialog
			.getByRole('combobox', { name: 'Number form', exact: true })
			.selectOption('oldStyle');
		await dialog.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(dialog).toBeHidden();
		const run = () =>
			editor.evaluate((element) => {
				const p = (element as DocxEditorElement).documentModel!.blocks[0]!;
				if (p.type !== 'paragraph') throw new Error('Expected paragraph');
				return { glow: p.runs[0]!.textGlow?.rad, form: p.runs[0]!.numForm };
			});
		expect(await run()).toEqual({ glow: 101600, form: 'oldStyle' });
		await expect(body.locator('[style*="text-shadow"]').first()).toBeVisible();

		await page.keyboard.press('Control+z');
		expect(await run()).toEqual({ glow: undefined, form: undefined });
		await page.keyboard.press('Control+y');
		expect((await run()).glow).toBe(101600);

		const pending = page.waitForEvent('download');
		await saveButton(page).click();
		const path = test.info().outputPath('effects.docx');
		await (await pending).saveAs(path);
		const { model } = await loadDocx(await readFile(path));
		const paragraph = model.blocks[0]!;
		if (paragraph.type !== 'paragraph') throw new Error('Expected exported paragraph');
		expect(paragraph.runs[0]).toMatchObject({ textGlow: { rad: 101600 }, numForm: 'oldStyle' });
	});
}
