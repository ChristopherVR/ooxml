import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { newDocument } from './helpers';

const FORMAT = 'application/x-ooxml-docx-copy+json';

const open = async (page: Page, framework: string, text: string, note: string) => {
	await page.goto(`/?framework=${framework}`);
	await newDocument(page);
	await page.locator('docx-editor').evaluate(
		(element, [text, note]) => {
			const host = element as DocxEditorElement;
			const line = (id: string, content: string) => ({
				type: 'paragraph' as const,
				id,
				runs: [{ text: content }],
			});
			const noteReference = { kind: 'footnote' as const, id: '1' };
			const paragraph = line('n1', note!);
			const runs = [{ text: '', noteMark: noteReference.kind }, ...paragraph.runs];
			host.documentModel = {
				...host.documentModel!,
				blocks: [
					{ ...line('p1', text!), runs: [{ text: text! }, { text: '', noteReference }] },
					line('p2', 'End'),
				],
				footnotes: [{ id: '1', blocks: [{ ...paragraph, runs }] }],
			};
		},
		[text, note],
	);
	const body = page.locator('docx-editor .dve-paper > .ProseMirror');
	await expect(body).toContainText(text);
	await body.click();
	return body;
};
/** The event for Ctrl+C or Ctrl+V with `data`, without the clipboard of the machine. */
const clipboard = (body: ReturnType<Page['locator']>, type: 'copy' | 'paste', data = {}) =>
	body.evaluate(
		(element, [type, data]) => {
			const clipboardData = new DataTransfer();
			for (const [format, text] of Object.entries(data)) clipboardData.setData(format, text);
			element.dispatchEvent(
				new ClipboardEvent(type, { clipboardData, bubbles: true, cancelable: true }),
			);
			return Object.fromEntries(
				clipboardData.types.map((format) => [format, clipboardData.getData(format)]),
			);
		},
		[type, data as Record<string, string>] as const,
	);

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: a footnote comes with its text into another window`, async ({
		page,
		context,
	}) => {
		const source = await open(page, framework, 'Source', 'The note of the source');
		await page.keyboard.press('Control+a');
		await expect.poll(async () => Object.keys(await clipboard(source, 'copy'))).toContain(FORMAT);
		const copied = await clipboard(source, 'copy');

		const other = await context.newPage();
		const target = await open(other, framework, 'Target', 'The note of the target');
		await other.keyboard.press('Control+End');
		await clipboard(target, 'paste', copied);
		await other.keyboard.type(' typed');
		await expect(target.locator('[data-docx-note-id]')).toHaveText(['1', '2']);
		await expect(target).toContainText('End typed');
		const notes = await other.locator('docx-editor').evaluate((element) => {
			const { footnotes } = (element as DocxEditorElement).documentModel!;
			return footnotes!.map(({ blocks }) =>
				blocks.map((block) => ('runs' in block ? block.runs.map(({ text }) => text).join('') : '')),
			);
		});
		expect(notes).toEqual([['The note of the target'], ['The note of the source']]);
	});

for (const mode of ['web item', 'ribbon Copy fallback'] as const)
	test(`ribbon Paste imports another window's footnote from a ${mode}`, async ({
		page,
		context,
	}) => {
		await context.grantPermissions(['clipboard-read', 'clipboard-write']);
		const source = await open(page, 'vanilla', 'Source', 'Note from the source');
		await page.keyboard.press('Control+a');
		await expect.poll(async () => Object.keys(await clipboard(source, 'copy'))).toContain(FORMAT);
		if (mode === 'ribbon Copy fallback') {
			await page.evaluate(() => {
				const exec = document.execCommand.bind(document);
				document.execCommand = (command, ...args) =>
					command === 'copy' ? false : exec(command, ...args);
			});
			await page.locator('docx-editor').getByRole('button', { name: 'Copy', exact: true }).click();
		} else {
			const data = await clipboard(source, 'copy');

			// Chromium keeps event clipboard formats separate from web custom formats.
			// Supply the source editor's actual selection through the asynchronous API.
			await page.evaluate(
				async ({ data, format }) => {
					const part = (type: string) => new Blob([data[type]!], { type });
					await navigator.clipboard.write([
						new ClipboardItem({
							'text/plain': part('text/plain'),
							'text/html': part('text/html'),
							[`web ${format}`]: part(format),
						}),
					]);
				},
				{ data, format: FORMAT },
			);
		}
		await expect
			.poll(() =>
				page.evaluate(async () => (await navigator.clipboard.read()).flatMap((i) => i.types)),
			)
			.toContain(`web ${FORMAT}`);

		const other = await context.newPage();
		const target = await open(other, 'react', 'Target', 'Note from the target');
		await other.keyboard.press('Control+End');
		const editor = other.locator('docx-editor');
		await editor.getByRole('button', { name: 'Paste', exact: true }).click();
		await expect(target).toContainText('Source');
		await expect(target.locator('[data-docx-note-id]')).toHaveText(['1', '2']);
		const bytes = await editor.evaluate(async (element) =>
			Array.from(await (element as DocxEditorElement).saveBytes()),
		);
		const saved = await JSZip.loadAsync(new Uint8Array(bytes));
		const notes = await saved.file('word/footnotes.xml')!.async('string');
		expect(notes.match(/<w:footnoteRef\b/g)).toHaveLength(2);
		expect(notes).toContain('Note from the source');
		expect(notes).toContain('Note from the target');

		await other.keyboard.press('Control+z');
		await expect(target.locator('[data-docx-note-id]')).toHaveText(['1']);
		await expect(target).not.toContainText('Source');
	});

test('a host keeps what copied text names in the page', async ({ page }) => {
	const body = await open(page, 'vanilla', 'Source', 'The note of the source');
	await page.locator('docx-editor').evaluate((element) => {
		(element as DocxEditorElement).customization = { copyBetweenWindows: false };
	});
	await page.keyboard.press('Control+a');
	// The code that would write it is there after the first copy.
	await clipboard(body, 'copy');
	await page.waitForTimeout(1000);
	const copied = await clipboard(body, 'copy');
	expect(copied['text/html']).toContain('Source');
	expect(Object.keys(copied)).not.toContain(FORMAT);
});
