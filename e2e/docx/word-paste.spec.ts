import { expect, test, type Locator } from '@playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { newDocument, reveal, waitForEditorFocus } from './helpers';
import { savedDocument } from './saved-document';

/** HTML Format data Word 16 put on the clipboard (src/core/docx/__fixtures__/clipboard). */
const wordHtml = (name: string) =>
	readFile(
		new URL(`../../src/core/docx/__fixtures__/clipboard/${name}.html`, import.meta.url),
		'utf8',
	);

async function paste(body: Locator, html: string, plain: string) {
	await body.evaluate(
		(element, { html, plain }) => {
			const data = new DataTransfer();
			if (html) data.setData('text/html', html);
			data.setData('text/plain', plain);
			element.dispatchEvent(
				new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }),
			);
		},
		{ html, plain },
	);
}

test('plain text paste checks T and ignores disabled, modified and composing shortcut keys', async ({
	page,
}) => {
	await page.goto('/');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const body = editor.locator('.dve-paper > .ProseMirror');
	await body.click();
	await paste(body, '', 'Only text');
	await page.keyboard.press('Control');
	const menu = editor.getByRole('menu', { name: 'Paste Options (Ctrl)' });
	await expect(menu.getByRole('menuitemcheckbox', { name: 'Keep Text Only' })).toHaveAttribute(
		'aria-checked',
		'true',
	);
	await expect(
		menu.getByRole('menuitemcheckbox', { name: 'Keep Source Formatting' }),
	).toBeDisabled();
	for (const key of ['k', 'm']) await page.keyboard.press(key);
	await menu.dispatchEvent('keydown', { key: 'T', isComposing: true, bubbles: true });
	await menu.dispatchEvent('keydown', { key: 'T', ctrlKey: true, bubbles: true });
	await expect(menu).toBeVisible();
	await page.keyboard.press('t');
	await expect(menu).toHaveCount(0);
	await expect(body).toHaveText('Only text');
	await page.keyboard.press('Escape');
	await expect(editor.locator('.dve-paste-options')).toHaveCount(0);
});

test('Word clipboard footnotes and image bytes stay in the saved package', async ({ page }) => {
	await page.goto('/');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const body = editor.locator('.dve-paper > .ProseMirror');
	await body.click();
	await paste(body, await wordHtml('word-table-notes'), 'Text with a note');
	const note = await savedDocument(page, 'note-paste.docx');
	expect(note.xml).toContain('<w:footnoteReference');
	const footnotes = await (
		await JSZip.loadAsync(note.bytes)
	)
		.file('word/footnotes.xml')!
		.async('string');
	expect(footnotes).toContain('footnote text.');
	await page.goto('/');
	await newDocument(page);
	await body.click();
	const src = await page.evaluate(() => {
		const canvas = document.createElement('canvas');
		canvas.width = canvas.height = 12;
		canvas.getContext('2d')!.fillRect(0, 0, 12, 12);
		return canvas.toDataURL();
	});
	await paste(
		body,
		`<html xmlns:w="urn:schemas-microsoft-com:office:word"><body><p class="MsoNormal">Logo <img src="${src}"></p></body></html>`,
		'Logo',
	);
	await expect(body.locator('img[data-docx-image]')).toHaveCount(1);
	const picture = await savedDocument(page, 'image-paste.docx');
	const media = (await JSZip.loadAsync(picture.bytes)).file(/^word\/media\/.+\.png$/iu);
	expect(media).toHaveLength(1);
	expect(await media[0]!.async('base64')).toBe(src.split(',')[1]);
});

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: Ctrl then M, K or T chooses how to paste Word text in place`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		const body = editor.locator('.dve-paper > .ProseMirror');
		await body.click();
		await paste(body, await wordHtml('word-styles'), 'Plain words');
		const button = editor.getByRole('button', { name: 'Paste Options (Ctrl)' });
		await expect(button).toBeVisible();
		const choose = async (key: string) => {
			await page.keyboard.press('Control');
			const menu = editor.getByRole('menu', { name: 'Paste Options (Ctrl)' });
			await expect(menu).toBeVisible();
			await page.keyboard.press(key);
			await expect(menu).toHaveCount(0);
			await expect(body).toBeFocused();
		};
		const source = await savedDocument(page, 'source-paste.docx');
		expect(source.xml).toContain('w:val="Heading1"');
		await choose('m');
		const merged = await savedDocument(page, 'merge-paste.docx');
		expect(merged.xml).not.toContain('w:val="Heading1"');
		expect(merged.xml).toMatch(/<w:b\b/u);
		await choose('k');
		expect((await savedDocument(page, 'keep-paste.docx')).xml).toContain('w:val="Heading1"');
		await choose('t');
		await expect(body).toHaveText('Plain words');
		await page.keyboard.press('Control+z');
		await expect(body).toContainText('Clipboard Heading');
		await expect(body).not.toContainText('Plain words');
	});
	test(`${framework}: a Word list pastes as a list and Paste Options paste it again as text`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		const body = editor.locator('.dve-paper > .ProseMirror');
		await body.click();
		await paste(body, await wordHtml('word-numbered'), 'Step one\nSub step a');
		await expect(body).toContainText('Sub sub step');
		const numbered = await editor.evaluate((element) =>
			(element as DocxEditorElement).documentModel!.blocks.flatMap((block) =>
				block.type === 'paragraph' && block.numbering
					? [[block.runs.map((run) => run.text).join(''), block.numbering.level]]
					: [],
			),
		);
		expect(numbered).toEqual([
			['Step one', 0],
			['Sub step a', 1],
			['Sub sub step', 2],
			['Sub step b', 1],
			['Step two', 0],
		]);
		// No marker text from Word's HTML reaches the document.
		await expect(body).not.toContainText('1)');

		const button = editor.getByRole('button', { name: 'Paste Options (Ctrl)' });
		await expect(button).toBeVisible();
		await button.click();
		await editor.getByRole('menuitemcheckbox', { name: 'Keep Text Only' }).click();
		await expect(body).toHaveText('Step oneSub step a');
		await page.keyboard.press('Control+z');
		await expect(body).toContainText('Sub sub step');

		// Typing ends the offer, as in Word.
		await page.keyboard.type('x');
		await expect(button).toBeHidden();
	});
}

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: a paste into a header brings its styles, fields and pictures`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		await editor.getByRole('tab', { name: 'Insert', exact: true }).click();
		const insertHeader = editor.getByRole('combobox', { name: 'Header', exact: true });
		await reveal(editor, insertHeader);
		await insertHeader.selectOption('blank');
		await insertHeader.selectOption('edit');
		const header = editor.locator('.dve-header .ProseMirror');
		await waitForEditorFocus(header);
		await paste(header, await wordHtml('word-styles'), 'Plain words');
		await expect(header).toContainText('Clipboard Heading');
		const src = await page.evaluate(() => {
			const canvas = document.createElement('canvas');
			canvas.width = canvas.height = 12;
			return canvas.toDataURL();
		});
		await paste(
			header,
			`<html xmlns:w="urn:schemas-microsoft-com:office:word"><body><p class="MsoNormal">Page <!--[if supportFields]><span style='mso-element:field-begin'></span> PAGE <span style='mso-element:field-separator'></span><![endif]-->1<!--[if supportFields]><span style='mso-element:field-end'></span><![endif]--> <img src="${src}"></p></body></html>`,
			'Page 1',
		);
		await expect(header.locator('img[data-docx-image]')).toHaveCount(1);
		const { bytes } = await savedDocument(page, 'header-paste.docx');
		const zip = await JSZip.loadAsync(bytes);
		const headers = await Promise.all(
			zip.file(/^word\/header\d+\.xml$/u).map((file) => file.async('string')),
		);
		const xml = headers.find((part) => part.includes('Clipboard Heading'))!;
		expect(xml).toMatch(/<w:instrText[^>]*> PAGE </u);
		expect(zip.file(/^word\/media\/.+\.png$/iu)).toHaveLength(1);
		expect(await zip.file('word/styles.xml')!.async('string')).toContain('Callout Text');
	});
}
