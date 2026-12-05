import { expect, test } from '@playwright/test';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { loadDocx } from '../../viewers/docx/packages/core/src';
import { readFileSync } from 'node:fs';
import { fileInput, waitForEditorFocus } from './helpers';

// Comments at a point (collapsed, or in an empty paragraph) show as a mark, and text typed at
// the end edge of a range stays outside it, as in Word.
for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: comment points show, and typing at a range's end stays outside it`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await (
			await fileInput(page)
		).setInputFiles({
			name: 'comment-anchors.docx',
			mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
			buffer: readFileSync(new URL('./support/comment-anchors.docx', import.meta.url)),
		});
		const editor = page.locator('docx-editor');
		const surface = editor.locator('.ProseMirror');
		await expect(surface).toBeVisible();
		const points = surface.locator('[data-docx-comment-point]');
		// A collapsed comment, one in an empty paragraph, and both edges of a range that holds only a
		// paragraph mark.
		await expect(points).toHaveCount(4);
		expect((await points.first().boundingBox())?.width).toBeGreaterThan(0);
		await editor.locator('office-ui-ribbon-actions [part="comments"]').click();
		await expect(editor.locator('office-ui-comments-pane .text')).toHaveCount(4);

		await surface.focus();
		await waitForEditorFocus(surface);
		await surface.evaluate((root) => {
			const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
			let text = walker.nextNode();
			while (text && text.textContent !== 'link') text = walker.nextNode();
			if (!text) throw new Error('No text node holds link');
			window.getSelection()!.collapse(text, 4);
		});
		await page.keyboard.type('X');
		await expect(surface).toContainText('linkX tail');
		const bytes = await editor.evaluate(async (element) =>
			Array.from(await (element as DocxEditorElement).saveBytes()),
		);
		const saved = await loadDocx(new Uint8Array(bytes));
		const commented = saved.model.blocks.flatMap((block) =>
			block.type === 'paragraph'
				? block.runs.filter((run) => run.text && run.commentIds?.length).map((run) => run.text)
				: [],
		);
		expect(commented).toEqual(['link']);
		expect(saved.model.comments).toHaveLength(4);
	});
}
