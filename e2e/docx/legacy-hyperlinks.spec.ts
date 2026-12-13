import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import { fileInput, saveCopyAsDocx } from './helpers';

test('opens ordinary legacy hyperlinks and preserves them in a DOCX copy', async ({ page }) => {
	// A synthetic desktop Word fixture with normal HTTPS and bookmark links. Do not follow links.
	const input = new URL(
		'../../src/core/docx/load/__fixtures__/legacy-doc/objects.doc',
		import.meta.url,
	);
	await page.goto('/');
	await (
		await fileInput(page)
	).setInputFiles({
		name: 'legacy-objects.doc',
		mimeType: 'application/msword',
		buffer: await readFile(input),
	});
	const content = page.locator('docx-editor .ProseMirror');
	await expect(content.getByRole('link', { name: 'ext link', exact: true })).toHaveAttribute(
		'href',
		'https://example.com/path?x=1',
	);
	await expect(content.getByRole('link', { name: 'to bookmark', exact: true })).toHaveAttribute(
		'href',
		'#BM_Target',
	);

	const pending = page.waitForEvent('download');
	await saveCopyAsDocx(page);
	const download = await pending;
	expect(download.suggestedFilename()).toMatch(/\.docx$/);
	const saved = await JSZip.loadAsync(await readFile(await download.path()));
	const document = await saved.file('word/document.xml')!.async('string');
	const relationships = await saved.file('word/_rels/document.xml.rels')!.async('string');
	expect(document).toContain('w:anchor="BM_Target"');
	expect(document).toContain('w:tooltip="Example tip"');
	expect(document).toContain('w:tooltip="Local tip"');
	expect(relationships).toContain('Target="https://example.com/path?x=1"');
});
