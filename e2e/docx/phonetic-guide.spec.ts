import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { loadDocx } from '../../viewers/docx/packages/core/src/index';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { dialogByHeading, newDocument, reveal, saveButton } from './helpers';

for (const framework of ['vanilla', 'react']) {
	test(`${framework}: Phonetic Guide adds, edits and removes guides by keyboard, and exports them`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		await editor.evaluate((element) => {
			const host = element as DocxEditorElement;
			host.documentModel = {
				...host.documentModel!,
				blocks: [{ type: 'paragraph', id: 'p', runs: [{ text: '東京 city' }] }],
			};
		});
		const body = editor.locator('.dve-paper > .ProseMirror');
		await body.click();
		await page.keyboard.press('Control+Home');
		await page.keyboard.press('Shift+ArrowRight');
		await page.keyboard.press('Shift+ArrowRight');
		const open = editor.getByRole('button', { name: 'Phonetic guide', exact: true });
		await reveal(editor, open);
		await open.click();
		const dialog = dialogByHeading(editor, 'Phonetic Guide');
		await expect(dialog).toBeVisible();
		await expect(dialog.getByText('does not suggest readings')).toBeVisible();
		const first = dialog.getByRole('textbox', { name: 'Reading for 東', exact: true });
		await expect(first).toBeFocused();
		await first.fill('とう');
		await page.keyboard.press('Tab');
		await page.keyboard.type('きょう');
		await dialog.getByRole('combobox', { name: 'Alignment', exact: true }).selectOption('left');
		await page.keyboard.press('Enter');
		await expect(dialog).toBeHidden();
		const guides = () =>
			editor.evaluate((element) => {
				const p = (element as DocxEditorElement).documentModel!.blocks[0]!;
				if (p.type !== 'paragraph') throw new Error('Expected paragraph');
				return p.runs
					.filter((run) => run.ruby)
					.map((run) => [run.ruby!.base, run.ruby!.annotation, run.ruby!.alignment]);
			});
		expect(await guides()).toEqual([
			['東', 'とう', 'left'],
			['京', 'きょう', 'left'],
		]);
		await expect(body.locator('ruby')).toHaveCount(2);

		await page.keyboard.press('Control+z');
		expect(await guides()).toEqual([]);
		await page.keyboard.press('Control+y');
		expect(await guides()).toHaveLength(2);

		const pending = page.waitForEvent('download');
		await saveButton(page).click();
		const path = test.info().outputPath('phonetic.docx');
		await (await pending).saveAs(path);
		const { model } = await loadDocx(await readFile(path));
		const paragraph = model.blocks[0]!;
		if (paragraph.type !== 'paragraph') throw new Error('Expected exported paragraph');
		expect(paragraph.runs.filter((run) => run.ruby).map((run) => run.ruby!.annotation)).toEqual([
			'とう',
			'きょう',
		]);

		await body.click();
		await page.keyboard.press('Control+Home');
		await page.keyboard.press('Shift+ArrowRight');
		await open.click();
		await dialog.getByRole('button', { name: 'Remove Guide', exact: true }).click();
		await expect(dialog).toBeHidden();
		expect(await guides()).toHaveLength(1);
		await open.click();
		await page.keyboard.press('Escape');
		await expect(dialog).toBeHidden();

		// A mouse click on Clear Reading takes the focus from the reading it is meant for.
		await page.keyboard.press('Control+z');
		expect(await guides()).toHaveLength(2);
		await body.click();
		await page.keyboard.press('Control+Home');
		await page.keyboard.press('Shift+ArrowRight');
		await page.keyboard.press('Shift+ArrowRight');
		await open.click();
		const second = dialog.getByRole('textbox', { name: 'Reading for 京', exact: true });
		await second.click();
		await dialog.getByRole('button', { name: 'Clear Reading', exact: true }).click();
		await expect(first).toHaveValue('とう');
		await expect(second).toHaveValue('');
		await dialog.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(dialog).toBeHidden();
		expect(await guides()).toEqual([['東', 'とう', 'left']]);
	});
}
