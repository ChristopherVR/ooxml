import { expect, test, type Page } from '@playwright/test';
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
			host.documentModel = {
				...host.documentModel!,
				blocks: [
					{ ...line('p1', text!), runs: [{ text: text! }, { text: '', noteReference }] },
					line('p2', 'End'),
				],
				footnotes: [{ id: '1', blocks: [line('n1', note!)] }],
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
