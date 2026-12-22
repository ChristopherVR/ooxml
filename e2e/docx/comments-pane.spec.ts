import { expect, test, type Locator, type Page } from '@playwright/test';
import type { EditorView } from 'prosemirror-view';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { loadDocx } from '../../viewers/docx/packages/core/src';
import JSZip from 'jszip';
import { readFileSync } from 'node:fs';
import { fileInput, newDocument, waitForEditorFocus } from './helpers';

// Word's comments pane is the shared `office-ui-comments-pane`; its controls live in the
// element's open shadow root, which Playwright's locators pierce. The pane only fires events, so
// each step also checks the document model the editor keeps.
const comments = (page: Page) =>
	page.locator('docx-editor').evaluate((element) =>
		((element as DocxEditorElement).documentModel?.comments ?? []).map((comment) => ({
			text: comment.text,
			parentId: comment.parentId ?? null,
			resolved: Boolean(comment.resolved),
		})),
	);

/** Selects `word` inside the text node that holds it (comment anchors split the paragraph). */
async function selectWord(surface: Locator, word: string) {
	await surface.focus();
	// Let the editor check its selection after taking focus, or that check can draw its older
	// selection over the one set here.
	await waitForEditorFocus(surface);
	await surface.evaluate((root, target) => {
		const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
		let text = walker.nextNode();
		while (text && !text.textContent!.includes(target)) text = walker.nextNode();
		if (!text) throw new Error(`No text node holds ${target}`);
		const at = text.textContent!.indexOf(target);
		window.getSelection()!.setBaseAndExtent(text, at, text, at + target.length);
	}, word);
	await expect
		.poll(() => surface.page().evaluate(() => window.getSelection()?.toString()))
		.toBe(word);
	// Native selectionchange is asynchronous. Keep focus in the document until the editor has
	// received it, before filling the pane's composer and moving focus out of the document.
	await expect
		.poll(() =>
			surface
				.page()
				.locator('docx-editor')
				.evaluate((element) => {
					const { state } = (element as unknown as { view: EditorView }).view;
					return state.doc.textBetween(state.selection.from, state.selection.to);
				}),
		)
		.toBe(word);
}

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: native comment whitespace remains visible and survives a reply`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await (
			await fileInput(page)
		).setInputFiles({
			name: 'comment-whitespace.docx',
			mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
			buffer: readFileSync(
				new URL('./support/word-comment-whitespace-native.docx', import.meta.url),
			),
		});
		const editor = page.locator('docx-editor');
		await expect(editor.locator('.ProseMirror')).toBeVisible();
		await editor.locator('office-ui-ribbon-actions [part="comments"]').click();
		const pane = editor.locator('office-ui-comments-pane');
		const original = ' lead \tA\nB\nC\u2011D\u00adE\n end ';
		expect(await pane.locator('.text').first().textContent()).toBe(original);
		await expect(pane.locator('.text').first()).toHaveCSS('white-space', 'pre-wrap');
		await pane.getByRole('button', { name: 'Reopen', exact: true }).click();
		await pane
			.getByRole('textbox', { name: 'Reply', exact: true })
			.fill('Reply\twith a tab\nand a paragraph');
		await pane.getByRole('button', { name: 'Reply', exact: true }).click();
		const bytes = await editor.evaluate(async (element) =>
			Array.from(await (element as DocxEditorElement).saveBytes()),
		);
		const restored = (await loadDocx(new Uint8Array(bytes))).model.comments!;
		expect(restored[0]!.text).toBe(original);
		expect(restored.at(-1)!.text).toBe('Reply\twith a tab\nand a paragraph');
		expect(restored.at(-1)!.parentId).toBe(restored[0]!.id);
	});

	test(`${framework}: the comments pane adds, replies, resolves, reopens, navigates and deletes`, async ({
		page,
	}) => {
		const errors: string[] = [];
		page.on('pageerror', (error) => errors.push(error.message));
		await page.setViewportSize({ width: 1600, height: 900 });
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		const surface = editor.locator('.ProseMirror');
		await surface.click();
		await page.keyboard.type('Alpha beta gamma');

		await selectWord(surface, 'Alpha');
		await editor.locator('office-ui-ribbon-actions [part="comments"]').click();
		const pane = editor.getByRole('complementary', { name: 'Comments' });
		await expect(pane).toBeVisible();
		const box = pane.getByRole('textbox', { name: 'New comment', exact: true });
		const add = pane.getByRole('button', { name: 'Add comment', exact: true });
		await box.fill('First note');
		await add.click();
		const cards = pane.locator('.dve-comment-card');
		await expect(cards).toHaveCount(1);

		await selectWord(surface, 'gamma');
		await box.fill('Second note');
		await add.click();
		await expect(cards).toHaveCount(2);
		const first = cards.filter({ hasText: 'First note' });
		const second = cards.filter({ hasText: 'Second note' });
		await expect
			.poll(() => comments(page))
			.toEqual([
				{ text: 'First note', parentId: null, resolved: false },
				{ text: 'Second note', parentId: null, resolved: false },
			]);

		// Reply to the first thread from its own reply box.
		await first.getByRole('textbox', { name: 'Reply', exact: true }).fill('A reply');
		await first.getByRole('button', { name: 'Reply', exact: true }).click();
		await expect(first.locator('.dve-comment-thread')).toHaveCount(2);
		await expect(first).toContainText('A reply');
		await expect
			.poll(async () => (await comments(page)).filter((comment) => comment.parentId).length)
			.toBe(1);

		// Resolve, then reopen.
		const resolved = async () =>
			(await comments(page)).find((comment) => comment.text === 'First note')?.resolved;
		await first.getByRole('button', { name: 'Resolve', exact: true }).click();
		await expect(first).toHaveAttribute('data-resolved', 'true');
		await expect.poll(resolved).toBe(true);
		await first.getByRole('button', { name: 'Reopen', exact: true }).click();
		await expect(first).toHaveAttribute('data-resolved', 'false');
		await expect.poll(resolved).toBe(false);

		// Arrow keys, Home and End move between threads; Enter selects one and the caret goes to
		// its anchor, which makes it the active thread.
		await first.focus();
		await expect(first).toBeFocused();
		await page.keyboard.press('ArrowDown');
		await expect(second).toBeFocused();
		await page.keyboard.press('Home');
		await expect(first).toBeFocused();
		await page.keyboard.press('End');
		await expect(second).toBeFocused();
		await page.keyboard.press('Enter');
		await expect(second).toHaveAttribute('aria-current', 'true');
		await expect(first).not.toHaveAttribute('aria-current', 'true');
		// Escape closes the pane and returns focus to the document, at that anchor.
		await page.keyboard.press('Escape');
		await expect(pane).toBeHidden();
		await expect(surface).toBeFocused();
		await page.keyboard.type('X');
		await expect(surface.locator('p').first()).toHaveText('Alpha beta Xgamma');
		await page.keyboard.press('Control+z');
		await expect(surface.locator('p').first()).toHaveText('Alpha beta gamma');

		// Clicking a thread also goes to its anchor.
		await editor.locator('office-ui-ribbon-actions [part="comments"]').click();
		await expect(pane).toBeVisible();
		await first.locator('.author').first().click();
		await expect(first).toHaveAttribute('aria-current', 'true');

		// Delete the second thread from its root comment.
		await second
			.locator('.dve-comment-thread')
			.first()
			.getByRole('button', { name: 'Delete', exact: true })
			.click();
		await expect(cards).toHaveCount(1);
		await expect(pane).not.toContainText('Second note');
		await expect
			.poll(async () => (await comments(page)).map((comment) => comment.text))
			.toEqual(['First note', 'A reply']);
		const bytes = await editor.evaluate(async (element) =>
			Array.from(new Uint8Array(await (await (element as DocxEditorElement).save()).arrayBuffer())),
		);
		const exported = await loadDocx(new Uint8Array(bytes));
		const thread = exported.model.comments!;
		expect(thread.map((comment) => comment.text)).toEqual(['First note', 'A reply']);
		expect(thread.every((comment) => /^\d+$/.test(comment.id))).toBe(true);
		expect(thread[1]!.parentId).toBe(thread[0]!.id);
		const zip = await JSZip.loadAsync(new Uint8Array(bytes));
		const xml = await zip.file('word/document.xml')!.async('string');
		for (const comment of thread) expect(xml).toContain(`<w:commentReference w:id="${comment.id}"`);
		expect(zip.file('word/commentsIds.xml')).not.toBeNull();
		expect(errors).toEqual([]);
	});

	test(`${framework}: a comment shows its picture and table and keeps them on edit`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await (
			await fileInput(page)
		).setInputFiles({
			name: 'comment-content.docx',
			mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
			buffer: await commentWithContent(),
		});
		const editor = page.locator('docx-editor');
		await expect(editor.locator('.ProseMirror')).toBeVisible();
		await editor.evaluate((element) => {
			(element as DocxEditorElement).reviewAuthor = 'Ann';
		});
		await editor.locator('office-ui-ribbon-actions [part="comments"]').click();
		const pane = editor.locator('office-ui-comments-pane');
		await expect(pane.locator('.content td')).toHaveText('Tea');
		const picture = pane.locator('.content img');
		await expect
			.poll(() => picture.evaluate((image) => (image as HTMLImageElement).naturalWidth))
			.toBe(1);
		await pane.locator('[data-action="edit"]').first().click();
		await pane.locator('textarea.edit-box').fill('Prices\nTea\n\nBye');
		await pane.getByRole('button', { name: 'Save', exact: true }).click();
		await expect(pane.locator('.content')).toContainText('Bye');
		await expect(pane.locator('.content td')).toHaveText('Tea');
		await expect(picture).toHaveCount(1);
	});
}

/** A document whose one comment, Ann's, holds a table and a one-pixel picture. */
async function commentWithContent(): Promise<Buffer> {
	const zip = await JSZip.loadAsync(
		readFileSync(new URL('./support/word-comment-whitespace-native.docx', import.meta.url)),
	);
	const xml = await zip.file('word/comments.xml')!.async('string');
	const text = (value: string) => `<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`;
	const picture =
		'<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
		'<wp:extent cx="190500" cy="190500"/><wp:docPr id="9" name="Dot"/>' +
		'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
		'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="9" name="Dot"/><pic:cNvPicPr/></pic:nvPicPr>' +
		'<pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rIdDot"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
		'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="190500" cy="190500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
		'</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
	const table =
		'<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>' +
		`<w:tr><w:tc>${text('Tea')}</w:tc></w:tr></w:tbl>`;
	zip.file(
		'word/comments.xml',
		xml.replace(
			/(<w:comment )([^>]*>)[\s\S]*?(<\/w:comment>)/,
			(_, open: string, attributes: string, close: string) =>
				open +
				attributes.replace(/w:author="[^"]*"/, 'w:author="Ann"') +
				text('Prices') +
				table +
				picture +
				text('End') +
				close,
		),
	);
	zip.file(
		'word/_rels/comments.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
			'<Relationship Id="rIdDot" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/dot.png"/></Relationships>',
	);
	zip.file(
		'word/media/dot.png',
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
		{ base64: true },
	);
	const types = await zip.file('[Content_Types].xml')!.async('string');
	if (!types.includes('Extension="png"'))
		zip.file(
			'[Content_Types].xml',
			types.replace(/(<Types[^>]*>)/, '$1<Default Extension="png" ContentType="image/png"/>'),
		);
	return zip.generateAsync({ type: 'nodebuffer' });
}
