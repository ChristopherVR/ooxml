import { expect, test, type Page } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { newDocument, reopenDocument } from './helpers';
import { savedDocument } from './saved-document';

test.use({ viewport: { width: 2100, height: 950 } });
const docx = (name: string, bytes: Uint8Array) => ({
	name,
	mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
	buffer: Buffer.from(bytes),
});

async function openComparison(page: Page, framework = 'vanilla') {
	await page.goto(`/?framework=${framework}`);
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const surface = editor.locator('.ProseMirror');
	await surface.click();
	await page.keyboard.type('The tide comes in at dawn.');
	const original = await savedDocument(page, 'original.docx');
	await page.keyboard.press('Control+a');
	await page.keyboard.type('The tide comes in at dusk.');
	const revised = await savedDocument(page, 'revised.docx');
	await editor.getByRole('tab', { name: 'Review', exact: true }).click();
	await editor.getByRole('button', { name: 'Compare', exact: true }).click();
	const dialog = editor.locator('.dve-compare-dialog');
	await expect(dialog).toBeVisible();
	const compare = dialog.getByRole('button', { name: 'Compare', exact: true });
	return { editor, surface, dialog, original, revised, compare };
}

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: Compare preserves unsaved changes and creates a separate reviewable copy`, async ({
		page,
	}) => {
		const { editor, surface, dialog, original, compare } = await openComparison(page, framework);
		await dialog.getByLabel('Use current document as').selectOption('revised');
		await dialog
			.getByLabel('Original document', { exact: true })
			.setInputFiles(docx('original.docx', original.bytes));
		await dialog.getByLabel('Label changes with').fill('Tide reviewer');
		if (framework === 'vanilla')
			await dialog.getByRole('dialog').screenshot({ path: 'test-results/compare-settings.png' });
		await compare.click();
		await expect(dialog.locator('ins')).toContainText('dusk');
		await expect(dialog.locator('del')).toContainText('dawn');
		if (framework === 'vanilla')
			await dialog.getByRole('dialog').screenshot({ path: 'test-results/compare-documents.png' });
		const saved = page.waitForEvent('download');
		await dialog.getByRole('button', { name: 'Download comparison' }).click();
		const download = await saved;
		expect(download.suggestedFilename()).toBe('Comparison.docx');
		await expect(surface).toHaveText('The tide comes in at dusk.');
		expect(await editor.evaluate((node) => (node as unknown as { dirty: boolean }).dirty)).toBe(
			true,
		);
		expect((await savedDocument(page, 'unchanged.docx')).xml).not.toMatch(/<w:(?:ins|del)\b/u);
		const bytes = await readFile(await download.path());
		await reopenDocument(page, 'Comparison.docx', bytes);
		const xml = (await savedDocument(page, 'compared.docx')).xml;
		expect(xml).toContain('w:author="Tide reviewer"');
		expect(xml).toMatch(/<w:ins\b/u);
		expect(xml).toMatch(/<w:del\b/u);
		await editor.getByRole('tab', { name: 'Review', exact: true }).click();
		await editor.getByRole('button', { name: 'Accept all', exact: true }).click();
		await expect(surface).toHaveText('The tide comes in at dusk.');
		await reopenDocument(page, 'Comparison-reject.docx', bytes);
		await editor.getByRole('tab', { name: 'Review', exact: true }).click();
		await editor.getByRole('button', { name: 'Reject all', exact: true }).click();
		await expect(surface).toHaveText('The tide comes in at dawn.');
	});

test('Compare validates input, compares two files by character and reports omitted parts', async ({
	page,
}) => {
	const { dialog, original, revised, compare } = await openComparison(page);
	await compare.click();
	await expect(dialog.getByRole('status')).toContainText('Choose an unencrypted DOCX');
	await dialog.getByLabel('Use current document as').selectOption('both');
	await dialog
		.getByLabel('Original document', { exact: true })
		.setInputFiles(docx('original.docx', original.bytes));
	await dialog
		.getByLabel('Revised document', { exact: true })
		.setInputFiles(docx('revised.docx', new Uint8Array(20)));
	await compare.click();
	await expect(dialog.getByRole('status')).toContainText('Unable to compare');
	await dialog
		.getByLabel('Revised document', { exact: true })
		.setInputFiles(docx('revised.docx', revised.bytes));
	await dialog.getByLabel('Show changes at').selectOption('character');
	await dialog.getByLabel('Formatting', { exact: true }).uncheck();
	await compare.click();
	await expect(dialog.locator('ins')).toHaveText('usk');
	await expect(dialog.locator('del')).toHaveText('awn');
	await expect(dialog).toContainText('Paragraph formatting');
	await dialog.getByRole('button', { name: 'Back' }).click();
	await expect(dialog.getByLabel('Formatting', { exact: true })).not.toBeChecked();
	await page.keyboard.press('Escape');
	await expect(dialog).toHaveCount(0);
});

test('a host can open the comparison in another session instead of downloading it', async ({
	page,
}) => {
	const { editor, dialog, revised, compare } = await openComparison(page);
	await dialog
		.getByLabel('Revised document', { exact: true })
		.setInputFiles(docx('revised.docx', revised.bytes));
	await compare.click();
	await expect(dialog.getByRole('status')).toContainText('Insertions: 0');
	await editor.evaluate((node) => {
		node.addEventListener('file-command', (event) => {
			const { command, fileName, bytes } = (event as CustomEvent).detail;
			if (command === 'openComparedDocument') {
				event.preventDefault();
				node.setAttribute('data-output', fileName);
				node.setAttribute('data-docx', String(bytes instanceof Uint8Array && bytes.byteLength > 0));
			}
		});
	});
	const downloads: string[] = [];
	page.on('download', (d) => downloads.push(d.suggestedFilename()));
	await dialog.getByRole('button', { name: 'Download comparison' }).click();
	await expect(editor).toHaveAttribute('data-output', 'Comparison.docx');
	await expect(editor).toHaveAttribute('data-docx', 'true');
	expect(downloads).toEqual([]);
});

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: Combine keeps the changes of two reviewed copies`, async ({ page }) => {
		const { editor, dialog, original, revised } = await openComparison(page, framework);
		await page.keyboard.press('Escape');
		await expect(dialog).toHaveCount(0);
		await editor.getByRole('button', { name: 'Combine', exact: true }).click();
		await expect(dialog.getByRole('dialog')).toContainText('Combine Documents');
		await dialog.getByLabel('Use current document as').selectOption('both');
		await dialog
			.getByLabel('Original document', { exact: true })
			.setInputFiles(docx('original.docx', original.bytes));
		await dialog
			.getByLabel('Revised document', { exact: true })
			.setInputFiles(docx('revised.docx', revised.bytes));
		await dialog.getByLabel('Label unmarked changes with').fill('Harbour editor');
		await dialog.getByRole('button', { name: 'Combine', exact: true }).click();
		await expect(dialog.locator('ins')).toContainText('dusk');
		await expect(dialog.locator('del')).toContainText('dawn');
		await expect(dialog.locator('.dve-compare-reviewers')).toContainText(
			'Changes by Harbour editor',
		);
		const saved = page.waitForEvent('download');
		await dialog.getByRole('button', { name: 'Download combined document' }).click();
		const download = await saved;
		expect(download.suggestedFilename()).toBe('Combined.docx');
		await reopenDocument(page, 'Combined.docx', await readFile(await download.path()));
		const { xml } = await savedDocument(page, 'combined.docx');
		expect(xml).toContain('w:author="Harbour editor"');
	});
