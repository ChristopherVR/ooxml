/**
 * Somebody else saves the OneDrive file that is open in the standalone editor. Separate changes are
 * combined and shown; changes to the same paragraph open the conflict dialog, and nothing is written
 * before the user chose. Graph is a test-only stand-in; the demo runs the real client.
 */
import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';
import { combinedNotice, saveConflict } from './save-conflict';
import { clickInEditor, fileNameLabel, openSample, saveButton, saveStateLabel } from './helpers';
import { savedDocument } from './saved-document';
import {
	ONEDRIVE_TEST_TOKEN,
	routeOneDriveGraph,
	type OneDriveGraphDouble,
} from './support/onedrive-graph';

const editor = (page: Page) => page.locator('docx-editor');
const text = (page: Page) => editor(page).locator('.ProseMirror').first();
const HEADING = 'Add a subtitle or date here';
const QUOTE = 'Clarity is a kindness to the reader.';

/** The stored document with texts replaced, as somebody else's editor would save it. */
async function changed(bytes: Buffer, replacements: Record<string, string>): Promise<Buffer> {
	const zip = await JSZip.loadAsync(bytes);
	let xml = await zip.file('word/document.xml')!.async('string');
	for (const [from, to] of Object.entries(replacements)) {
		expect(xml).toContain(from);
		xml = xml.replace(from, to);
	}
	zip.file('word/document.xml', xml);
	return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
async function storedText(bytes: Buffer): Promise<string> {
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	return [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map(([, run]) => run).join('');
}

async function changeRemotely(graph: OneDriveGraphDouble, replacements: Record<string, string>) {
	const file = graph.files.get('mine')!;
	file.bytes = await changed(file.bytes, replacements);
	file.revision += 1;
}

/** Opens Plan.docx from the OneDrive place. */
async function openPlan(page: Page, framework: string): Promise<OneDriveGraphDouble> {
	await openSample(page, framework);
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
	const signIn = page.getByRole('dialog', { name: 'Connect OneDrive (demo)' });
	await signIn.getByLabel('Access token').fill(ONEDRIVE_TEST_TOKEN);
	await signIn.getByRole('button', { name: 'Continue', exact: true }).click();
	await cloud.locator('[data-view="recent"]').click();
	await cloud.getByRole('option', { name: /Plan\.docx/u }).click();
	await expect(fileNameLabel(page)).toHaveText('Plan.docx', { timeout: 30_000 });
	await expect(editor(page).locator('.dve-backstage')).toBeHidden();
	return graph;
}

/** Types at the end of the paragraph with `content`. */
async function typeAfter(page: Page, content: string, added: string) {
	await clickInEditor(text(page).locator('p', { hasText: content }).first());
	await page.keyboard.press('End');
	await page.keyboard.type(added);
	await expect(saveStateLabel(page)).toHaveText('Unsaved changes');
}

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: a version is chosen for a change both made, and the editor shows the result`, async ({
		page,
	}) => {
		const graph = await openPlan(page, framework);
		await clickInEditor(text(page).locator('p', { hasText: QUOTE }).first(), { clickCount: 3 });
		await page.keyboard.type('Clarity is a kindness to the writer.');
		await changeRemotely(graph, {
			[QUOTE]: 'Clarity is a kindness to the listener.',
			[HEADING]: 'A plan by a colleague',
		});
		await saveButton(page).click();
		const conflict = saveConflict(page);
		await expect(conflict.dialog).toBeVisible({ timeout: 30_000 });
		expect(graph.writes).toStrictEqual([]);
		await conflict.action('choose').click();
		await expect(conflict.overlaps).toHaveCount(1);
		await expect(conflict.overlaps).toContainText('to the listener.');
		await expect(conflict.apply).toBeDisabled();
		await conflict.overlaps.locator('input[value="mine"]').check();
		await conflict.apply.click();
		await expect(saveStateLabel(page)).toHaveText('Saved to OneDrive', { timeout: 30_000 });
		expect(graph.writes).toStrictEqual(['mine']);
		await expect(text(page)).toContainText('Clarity is a kindness to the writer.');
		await expect(text(page)).toContainText('A plan by a colleague');
		await expect(combinedNotice(page)).toBeVisible();
		const stored = await storedText(graph.files.get('mine')!.bytes);
		expect(stored).toContain('Clarity is a kindness to the writer.');
		expect(stored).toContain('A plan by a colleague');
		expect(stored).not.toContain('to the listener.');

		// The next save is an ordinary one, from the combined file.
		await typeAfter(page, 'A plan by a colleague', ' and me');
		await saveButton(page).click();
		await expect(saveStateLabel(page)).toHaveText('Saved to OneDrive', { timeout: 30_000 });
		expect(graph.writes).toStrictEqual(['mine', 'mine']);
		await expect(combinedNotice(page)).toHaveCount(0);
		expect(await storedText(graph.files.get('mine')!.bytes)).toContain(
			'A plan by a colleague and me',
		);
	});

test('separate changes are combined and shown without a question', async ({ page }) => {
	const graph = await openPlan(page, 'vanilla');
	await typeAfter(page, QUOTE, ' Always.');
	await changeRemotely(graph, { [HEADING]: 'A plan by a colleague' });
	await saveButton(page).click();
	await expect(text(page)).toContainText('A plan by a colleague', { timeout: 30_000 });
	await expect(text(page)).toContainText(`${QUOTE} Always.`);
	await expect(saveStateLabel(page)).toHaveText('Saved to OneDrive');
	await expect(saveConflict(page).dialog).toHaveCount(0);
	// An undo must not take back what the colleague wrote.
	await text(page).press('ControlOrMeta+z');
	await expect(text(page)).not.toContainText(`${QUOTE} Always.`);
	await expect(text(page)).toContainText('A plan by a colleague');
	await expect(text(page)).toContainText(QUOTE);
});

test('keeping on editing saves nothing and leaves the document unsaved', async ({ page }) => {
	const graph = await openPlan(page, 'vanilla');
	await clickInEditor(text(page).locator('p', { hasText: QUOTE }).first(), { clickCount: 3 });
	await page.keyboard.type('Mine.');
	await changeRemotely(graph, { [QUOTE]: 'Theirs.' });
	await saveButton(page).click();
	const conflict = saveConflict(page);
	await expect(conflict.dialog).toBeVisible({ timeout: 30_000 });
	await page.keyboard.press('Escape');
	await expect(conflict.dialog).toHaveCount(0);
	await expect(saveStateLabel(page)).toHaveText('Unsaved changes');
	await expect(text(page)).toContainText('Mine.');
	expect(graph.writes).toStrictEqual([]);
});

test('opening the latest version downloads the own one first', async ({ page }) => {
	const graph = await openPlan(page, 'vanilla');
	await clickInEditor(text(page).locator('p', { hasText: QUOTE }).first(), { clickCount: 3 });
	await page.keyboard.type('Mine.');
	await changeRemotely(graph, { [QUOTE]: 'Theirs.' });
	await saveButton(page).click();
	const downloading = page.waitForEvent('download');
	await saveConflict(page).action('latest').click();
	const download = await downloading;
	expect(download.suggestedFilename()).toBe('Plan (My changes).docx');
	expect(await storedText(await readFile(await download.path()))).toContain('Mine.');
	await expect(text(page)).toContainText('Theirs.', { timeout: 30_000 });
	await expect(saveStateLabel(page)).toHaveText('Saved to OneDrive');
	expect(graph.writes).toStrictEqual([]);
});

test('the dialog fits a phone, right-to-left pages and forced colours', async ({ page }) => {
	const graph = await openPlan(page, 'vanilla');
	await clickInEditor(text(page).locator('p', { hasText: QUOTE }).first(), { clickCount: 3 });
	await page.keyboard.type('Mine.');
	await changeRemotely(graph, { [QUOTE]: 'Theirs.' });
	await saveButton(page).click();
	const conflict = saveConflict(page);
	await expect(conflict.dialog).toBeVisible({ timeout: 30_000 });
	await page.setViewportSize({ width: 320, height: 560 });
	await page.emulateMedia({ forcedColors: 'active' });
	await page.evaluate(() => (document.documentElement.dir = 'rtl'));
	const fits = () =>
		conflict.dialog.evaluate((dialog) => {
			const inner = [dialog, ...dialog.querySelectorAll('*')].filter(
				(node) =>
					node.scrollWidth > node.clientWidth + 1 && getComputedStyle(node).overflowX !== 'visible',
			);
			const box = dialog.getBoundingClientRect();
			return { wide: inner.length, left: box.left >= 0, right: box.right <= innerWidth };
		});
	expect(await fits()).toEqual({ wide: 0, left: true, right: true });
	await conflict.action('choose').click();
	expect(await fits()).toEqual({ wide: 0, left: true, right: true });
	await conflict.dialog.locator('[data-rest="theirs"]').click();
	await expect(conflict.apply).toBeInViewport();
	await conflict.apply.click();
	await expect(text(page)).toContainText('Theirs.', { timeout: 30_000 });
});
