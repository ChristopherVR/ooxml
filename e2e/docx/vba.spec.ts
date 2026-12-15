import { readFile } from 'node:fs/promises';
import { expect, test, type Locator, type Page } from '@playwright/test';
import JSZip from 'jszip';

import { loadDocx } from '../../viewers/docx/packages/core/src/index';
import { demoReady, reopenDocument, saveButton } from './helpers';
import { macroDocument } from './support/macro-files';

async function expectDefaultConsent(page: Page, writer: boolean) {
	const trust = page.locator('office-ui-vba-trust-bar');
	if (writer) await expect(trust).toHaveCount(0);
	else await expect(trust.getByRole('button', { name: 'Enable Content' })).toBeVisible();
}

async function isBold(body: Locator) {
	return body.evaluate((node) => {
		const text = document.createTreeWalker(node, NodeFilter.SHOW_TEXT).nextNode();
		return !!text?.parentElement && Number(getComputedStyle(text.parentElement).fontWeight) > 500;
	});
}

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	for (const writer of [false, true]) {
		const extension = writer ? '.odt' : '.docm';
		test(`${framework}: choose, enable and run ${extension} macro, undo, save and reopen`, async ({
			page,
		}) => {
			const url = '/?framework=' + framework;
			await page.goto(url);
			await demoReady(page);
			const input = page.waitForEvent('filechooser');
			await page.locator('#browse').click();
			const chooser = await input;
			const accept = await chooser.element().getAttribute('accept');
			expect(accept?.split(',')).toContain(extension);
			const original = await macroDocument(writer);
			await chooser.setFiles({
				name: 'Greeting' + extension,
				mimeType: writer
					? 'application/vnd.oasis.opendocument.text'
					: 'application/vnd.ms-word.document.macroEnabled.12',
				buffer: Buffer.from(original),
			});
			const editor = page.locator('docx-editor');
			const body = editor.locator('.ProseMirror').first();
			await expect(body).toHaveText('Hello');
			await expect(editor.locator('input.dve-file-input')).toHaveAttribute('accept', accept!);
			await expectDefaultConsent(page, writer);
			await editor.locator('[role="tab"][data-tab="view"]').click();
			await editor.getByRole('button', { name: 'Macros', exact: true }).click();
			if (writer) {
				const picker = page.locator('office-ui-vba-basic-picker');
				const next = picker.getByRole('button', { name: 'Continue' });
				await expect(next).toBeDisabled();
				await picker.getByRole('checkbox', { name: 'Standard.Entry' }).check();
				await expect(picker.getByRole('checkbox', { name: 'Reports.Helpers' })).not.toBeChecked();
				await next.click();
			}
			const macros = page.locator('office-ui-vba-macros-dialog');
			const entries = macros.getByRole('listbox');
			await expect(entries.getByRole('option')).toHaveCount(1);
			await entries.getByRole('option', { name: 'StyleGreeting', exact: true }).click();
			const run = macros.getByRole('button', { name: 'Run', exact: true });
			await expect(run).toBeDisabled();
			await macros.getByRole('button', { name: 'Enable Content' }).click();
			await expect(run).toBeEnabled();
			await expect(body).toHaveText('Hello');
			await run.click();
			const greeting = writer ? 'Hello Writer' : 'Hello Word';
			await expect(body).toHaveText(greeting);
			await expect.poll(() => isBold(body)).toBe(true);

			const toolbar = editor.locator('.dve-titlebar .qat');
			await toolbar.getByRole('button', { name: 'Undo', exact: true }).click();
			await expect.poll(() => isBold(body)).toBe(false);
			await toolbar.getByRole('button', { name: 'Redo', exact: true }).click();
			await expect.poll(() => isBold(body)).toBe(true);
			await expect(body).toHaveText(greeting);

			const download = page.waitForEvent('download');
			await saveButton(page).click();
			const artifact = await download;
			expect(artifact.suggestedFilename()).toMatch(writer ? /\.docx$/iu : /\.docm$/iu);
			const saved = await readFile(await artifact.path());
			const zip = await JSZip.loadAsync(saved);
			expect(zip.file(/^Basic\//)).toEqual([]);
			const vba = 'word/vbaProject.bin';
			if (writer) expect(zip.file(vba)).toBeNull();
			else {
				const source = await JSZip.loadAsync(original);
				expect(await zip.file(vba)!.async('uint8array')).toEqual(
					await source.file(vba)!.async('uint8array'),
				);
			}
			const { model } = await loadDocx(saved);
			const paragraph = model.blocks[0];
			if (paragraph?.type !== 'paragraph') throw new Error('Missing paragraph');
			expect(paragraph).toMatchObject({
				align: 'center',
				spacingBeforeTwips: 144,
				spacingAfterTwips: 288,
			});
			expect(paragraph.runs.map((run) => run.text).join('')).toBe(greeting);
			for (const run of paragraph.runs)
				expect(run).toMatchObject({ bold: true, fontFamily: 'Georgia', fontSize: 18 });

			const reopened = await page.context().newPage();
			try {
				await reopened.goto(url);
				await reopenDocument(reopened, artifact.suggestedFilename(), saved);
				const text = reopened.locator('docx-editor .ProseMirror').first();
				await expect(text).toHaveText(greeting);
				await expect.poll(() => isBold(text)).toBe(true);
				await expectDefaultConsent(reopened, writer);
			} finally {
				await reopened.close();
			}
		});
	}
}
