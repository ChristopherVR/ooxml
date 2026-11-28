import { expect, test, type Page } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { reopenDocument } from './helpers';

const fixtures = new URL(
	'../../src/core/docx/layout/fixtures/word-layout-reports/',
	import.meta.url,
);

/** Opens a fixture in Print Layout and returns the last word of each paragraph's first line. */
async function firstLineEnds(page: Page, name: string): Promise<string[]> {
	await page.setViewportSize({ width: 1400, height: 900 });
	await page.goto('/?framework=vanilla');
	await reopenDocument(page, `${name}.docx`, await readFile(new URL(`${name}.docx`, fixtures)));
	const editor = page.locator('docx-editor');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	const layout = editor.getByRole('combobox', { name: 'Layout view', exact: true });
	await layout.selectOption('print');
	await expect(layout).toHaveValue('print');
	const lines = editor.locator('.dve-print-page .dve-print-line');
	await expect(lines.first()).toContainText('Lorem');
	const texts = await lines.evaluateAll((elements) =>
		elements.map((element) => (element.textContent ?? '').trim()),
	);
	return texts.filter((text) => text.startsWith('Lorem')).map((text) => text.split(/\s+/).at(-1)!);
}

test('a run without w14:ligatures is measured without ligatures, like Word (#444)', async ({
	page,
}) => {
	// Word 16 ends line 1 at "efficitur" in both files: its default is no ligatures.
	expect(await firstLineEnds(page, 'issue-444-ligatures-default')).toEqual(['efficitur']);
	// Drawn as measured: without the "tti" and "ffi" ligatures.
	const drawn = await page
		.locator('docx-editor .dve-print-line span')
		.filter({ hasText: 'efficitur' })
		.first()
		.evaluate((span) => getComputedStyle(span).fontVariantLigatures);
	expect(drawn).toBe('none');
	const editor = page.locator('docx-editor');
	await editor.getByRole('combobox', { name: 'Layout view', exact: true }).selectOption('draft');
	const editing = await editor.locator('.dve-paper .ProseMirror').evaluate((root) => {
		const text = document.createTreeWalker(root, NodeFilter.SHOW_TEXT).nextNode();
		return getComputedStyle(text!.parentElement!).fontVariantLigatures;
	});
	expect(editing).toBe('none');
	expect(await firstLineEnds(page, 'issue-444-ligatures-none-control')).toEqual(['efficitur']);
});

test('11 pt text is measured at 14.6667 px, not 14.66 px, like Word (#445)', async ({ page }) => {
	// Right indents 560 to 566 twips: Word keeps "labore" on line 1 at 560 and 561 only.
	expect(await firstLineEnds(page, 'issue-445-font-size-11pt')).toEqual([
		'labore',
		'labore',
		'ut',
		'ut',
		'ut',
		'ut',
		'ut',
	]);
	// 12 pt (16 px) is a whole size: right indents 518 to 524, Word keeps "ut" up to 521.
	expect(await firstLineEnds(page, 'issue-445-font-size-12pt-control')).toEqual([
		'ut',
		'ut',
		'ut',
		'ut',
		'tempor',
		'tempor',
		'tempor',
	]);
});
