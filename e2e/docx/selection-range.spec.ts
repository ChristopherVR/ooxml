import { expect, test } from '@playwright/test';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { fileInput } from './helpers';
import { fieldDocx } from './field-fixtures';

test('a Print Layout selection is reported in the positions the automation tools take', async ({
	page,
}) => {
	await page.goto('/?framework=vanilla');
	await (
		await fileInput(page)
	).setInputFiles({
		name: 'field.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await fieldDocx(),
	});
	const editor = page.locator('docx-editor');
	await expect(editor.locator('[data-field="AUTHOR"]').first()).toContainText('Ann');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('combobox', { name: 'Layout view', exact: true }).selectOption('print');
	await expect(editor.locator('.dve-canvas')).toHaveAttribute('data-document-view', 'print');
	const line = editor.locator('.dve-print-line', { hasText: 'wrote' }).first();
	await expect(line).toBeVisible();
	await editor.evaluate((element) => {
		const seen: unknown[] = [];
		(window as unknown as { ranges: unknown[] }).ranges = seen;
		element.addEventListener('selection-change', (event) =>
			seen.push((event as CustomEvent).detail),
		);
	});

	// A click between the w and the r of "wrote", then three characters selected with the keyboard.
	const point = await line.evaluate((node) => {
		const walker = document.createTreeWalker(node, NodeFilter.SHOW_TEXT);
		for (let text = walker.nextNode(); text; text = walker.nextNode()) {
			const at = text.textContent!.indexOf('wrote');
			if (at < 0) continue;
			const range = document.createRange();
			range.setStart(text, at + 1);
			range.setEnd(text, at + 2);
			const rect = range.getBoundingClientRect();
			return { x: rect.left + 1, y: rect.top + rect.height / 2 };
		}
		return undefined;
	});
	await page.mouse.click(point!.x, point!.y);
	for (let i = 0; i < 3; i++) await page.keyboard.press('Shift+ArrowRight');

	// The runs of the file: Author:, the field's begin, code, separate, Ann, end, then " wrote this.".
	const expected = {
		start: { paragraphId: 'p0', runIndex: 6, offset: 2 },
		end: { paragraphId: 'p0', runIndex: 6, offset: 5 },
		text: 'rot',
	};
	await expect
		.poll(() => editor.evaluate((element) => (element as DocxEditorElement).getSelectionRange()))
		.toEqual(expected);
	const ranges = () => page.evaluate(() => (window as unknown as { ranges: unknown[] }).ranges);
	expect((await ranges()).at(-1)).toEqual(expected);
	expect(await ranges()).toContainEqual({
		start: { paragraphId: 'p0', runIndex: 6, offset: 2 },
		end: { paragraphId: 'p0', runIndex: 6, offset: 2 },
		text: '',
	});
});
