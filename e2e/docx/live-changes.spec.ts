/**
 * A OneDrive file that two people work in at the same time, in the demo against a test-only Graph
 * stand-in (`live: true`): what somebody else stores appears in the open document without moving
 * the caret or touching the undo history, and the own edits are saved by themselves.
 */
import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { fileNameLabel, openSample, saveStateLabel } from './helpers';
import { savedDocument } from './saved-document';
import {
	ONEDRIVE_TEST_TOKEN,
	routeOneDriveGraph,
	type OneDriveGraphDouble,
} from './support/onedrive-graph';

/** Without notifications the drive is asked every 15 seconds. */
const ARRIVES = { timeout: 45_000 };

const editor = (page: Page) => page.locator('docx-editor');
const surface = (page: Page) => editor(page).locator('.ProseMirror').first();
const autosave = (page: Page) =>
	editor(page).locator('.dve-titlebar').getByRole('switch', { name: 'AutoSave' });

const documentXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
const storedXml = (graph: OneDriveGraphDouble) => documentXml(graph.files.get('mine')!.bytes);

/** Somebody else's application stores the file with a change. */
async function changeXml(graph: OneDriveGraphDouble, change: (xml: string) => string) {
	const zip = await JSZip.loadAsync(graph.files.get('mine')!.bytes);
	const xml = await zip.file('word/document.xml')!.async('string');
	const next = change(xml);
	expect(next).not.toBe(xml);
	zip.file('word/document.xml', next);
	graph.changeRemotely('mine', await zip.generateAsync({ type: 'nodebuffer' }));
}

async function openStored(page: Page): Promise<OneDriveGraphDouble> {
	await openSample(page, 'vanilla');
	const bytes = Buffer.from((await savedDocument(page, 'sample.docx')).bytes);
	const graph = await routeOneDriveGraph(page, { mine: { name: 'Plan.docx', bytes } });
	await editor(page).locator('.dve-ribbon .file').click();
	await editor(page)
		.locator('.dve-backstage .item', { hasText: /^Open$/ })
		.click();
	await editor(page)
		.locator('office-ui-open-places')
		.getByRole('tab', { name: 'OneDrive' })
		.click();
	const cloud = editor(page).locator('office-ui-cloud-files');
	await cloud.getByRole('button', { name: 'Sign in', exact: true }).click();
	const dialog = page.getByRole('dialog', { name: 'Connect OneDrive (demo)' });
	await dialog.getByLabel('Access token').fill(ONEDRIVE_TEST_TOKEN);
	await dialog.getByRole('button', { name: 'Continue', exact: true }).click();
	await cloud.locator('[data-view="recent"]').click();
	await cloud.getByRole('option', { name: /Plan\.docx/ }).click();
	await expect(fileNameLabel(page)).toHaveText('Plan.docx', { timeout: 30_000 });
	await expect(autosave(page)).toBeChecked();
	await expect(saveStateLabel(page)).toHaveText('Saved to OneDrive');
	return graph;
}

async function caretAtEnd(page: Page) {
	await surface(page).focus();
	await page.keyboard.press('Control+End');
}

for (const layout of ['draft', 'print'] as const)
	test(`${layout}: shows what somebody else stores around the caret and saves by itself`, async ({
		page,
	}) => {
		test.setTimeout(180_000);
		const graph = await openStored(page);
		await editor(page).evaluate(
			(element, view) => (element as unknown as { setView(view: string): void }).setView(view),
			layout,
		);
		await caretAtEnd(page);
		await page.keyboard.type(' Mine.');
		await expect.poll(() => storedXml(graph), ARRIVES).toContain('Mine.');
		await expect(saveStateLabel(page)).toHaveText('Saved to OneDrive', ARRIVES);
		const last = surface(page).locator('p').last();
		const caret = layout === 'print' ? editor(page).locator('.dve-print-caret') : last;
		// The caret is drawn anew with the page, and is briefly not there.
		const top = async () => (await caret.boundingBox())?.y ?? Number.NaN;
		// The text the user works in stays where it is on screen, at the top of the page and below it.
		for (const title of ['Title by Eve', 'Title by Ann']) {
			await expect(caret).toBeVisible();
			const before = await top();
			await changeXml(graph, (xml) =>
				xml
					.replace(/Document title|Title by Eve/, title)
					.replace(/<w:body>/, `$&${'<w:p><w:r><w:t>Was here.</w:t></w:r></w:p>'.repeat(3)}`),
			);
			await expect(surface(page)).toContainText(title, ARRIVES);
			await expect.poll(async () => Math.abs((await top()) - before)).toBeLessThan(8);
			await expect(saveStateLabel(page)).toHaveText('Saved to OneDrive');
		}

		// The keyboard is still where it was.
		await page.keyboard.type(' More.');
		await expect(last).toContainText('Mine. More.');
		await expect.poll(() => storedXml(graph), ARRIVES).toContain('More.');
		expect(await storedXml(graph)).toContain('Title by Ann');

		for (let count = 0; count < 5; count++) await page.keyboard.press('Control+z');
		await expect(surface(page)).not.toContainText('Mine.');
		await expect(surface(page)).toContainText('Title by Ann');
		await expect.poll(() => storedXml(graph), ARRIVES).not.toContain('Mine.');
		expect(await storedXml(graph)).toContain('Title by Ann');
		await expect(saveStateLabel(page)).toHaveText('Saved to OneDrive', ARRIVES);

		// Nor does the view go to the caret when the user reads another part.
		const canvas = editor(page).locator('.dve-canvas');
		expect(await canvas.evaluate((element) => element.scrollTop)).toBeGreaterThan(100);
		await canvas.evaluate((element) => (element.scrollTop = 0));
		await changeXml(graph, (xml) => xml.replace('Title by Ann', 'Title by Bob'));
		await expect(surface(page)).toContainText('Title by Bob', ARRIVES);
		await page.waitForTimeout(300);
		expect(await canvas.evaluate((element) => element.scrollTop)).toBeLessThan(8);
	});

test('waits for a file that another app has locked', async ({ page }) => {
	test.setTimeout(120_000);
	const graph = await openStored(page);
	graph.failUploads(423);
	await caretAtEnd(page);
	await page.keyboard.type(' Mine.');
	const notice = editor(page).locator('[data-live-notice]');
	await expect(notice).toContainText('in use in another app', ARRIVES);
	await expect(saveStateLabel(page)).toHaveText('Waiting to save');
	expect(graph.writes).toStrictEqual([]);
	graph.failUploads(0);
	await expect.poll(() => storedXml(graph), ARRIVES).toContain('Mine.');
	await expect(saveStateLabel(page)).toHaveText('Saved to OneDrive', ARRIVES);
	await expect(notice).not.toContainText('in use in another app');
});

test('leaves the file alone while AutoSave is off', async ({ page }) => {
	test.setTimeout(120_000);
	const graph = await openStored(page);
	await autosave(page).focus();
	await page.keyboard.press('Space');
	await expect(autosave(page)).not.toBeChecked();
	await caretAtEnd(page);
	await page.keyboard.type(' Mine.');
	await changeXml(graph, (xml) => xml.replace('Document title', 'Title by Ann'));
	await page.waitForTimeout(6_000);
	await expect(surface(page)).toContainText('Document title');
	await expect(saveStateLabel(page)).toHaveText('Unsaved changes');
	expect(graph.writes).toStrictEqual([]);
	await autosave(page).click();
	await expect(surface(page)).toContainText('Title by Ann', ARRIVES);
	await expect.poll(() => storedXml(graph), ARRIVES).toContain('Mine.');
	expect(await storedXml(graph)).toContain('Title by Ann');
});
