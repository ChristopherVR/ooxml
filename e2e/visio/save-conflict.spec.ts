/**
 * Somebody else saves the OneDrive drawing that is open in the standalone viewer. Separate changes
 * are combined and shown; both changing one shape opens the conflict dialog. Graph is a test-only
 * stand-in; the demos run the real client.
 */
import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { combinedNotice, saveConflict } from '../docx/save-conflict';
import { openDemo } from './demo-page';
import { createVsdxFixture } from './fixture.mjs';
import { downloadCopy, fileBackstage } from './ribbon';
import {
	ONEDRIVE_TEST_TOKEN,
	routeOneDriveGraph,
	type OneDriveGraphDouble,
} from './support/onedrive-graph';

type VisioViewerElement = HTMLElementTagNameMap['visio-viewer'];
const PAGE = 'visio/pages/page1.xml';
const paper = (page: Page) => page.locator('visio-viewer svg.paper');
/** The text of the drawing's only page; a merged file can name its part differently. */
async function pageXml(bytes: Buffer): Promise<string> {
	const zip = await JSZip.loadAsync(bytes);
	return zip.file(/^visio\/pages\/page(?!s\.xml)[^/]*\.xml$/u)[0]!.async('string');
}

async function changed(bytes: Buffer, change: (xml: string) => string): Promise<Buffer> {
	const zip = await JSZip.loadAsync(bytes);
	const before = await zip.file(PAGE)!.async('string');
	const after = change(before);
	expect(after).not.toBe(before);
	zip.file(PAGE, after);
	return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

/** Two shapes: the fixture's own, and one more below it. */
const twoShapes = async () =>
	changed(await createVsdxFixture('Cloud drawing'), (xml) => {
		const shape = /<Shape .*<\/Shape>/u.exec(xml)![0];
		return xml.replace(
			shape,
			shape +
				shape
					.replace('ID="1" NameU="Import test"', 'ID="2" NameU="Second"')
					.replace('N="PinY" V="7"', 'N="PinY" V="4"')
					.replace('Cloud drawing', 'Second shape'),
		);
	});

async function changeRemotely(cloud: OneDriveGraphDouble, change: (xml: string) => string) {
	const item = cloud.items.get('mine')!;
	item.bytes = await changed(item.bytes, change);
	item.revision += 1;
}

async function openPlan(page: Page, path: string): Promise<OneDriveGraphDouble> {
	const cloud = await routeOneDriveGraph(page, {
		mine: { name: 'Plan.vsdx', bytes: await twoShapes() },
	});
	await openDemo(page, path);
	const viewer = page.locator('visio-viewer');
	await fileBackstage(viewer, 'open');
	await viewer.locator('office-ui-open-places').getByRole('tab', { name: 'OneDrive' }).click();
	await viewer.getByRole('button', { name: 'Sign in', exact: true }).click();
	await page.getByText('Quick personal test').click();
	await page.getByLabel('Access token').fill(ONEDRIVE_TEST_TOKEN);
	await page.getByRole('button', { name: 'Continue', exact: true }).click();
	await viewer.getByRole('button', { name: 'Recent', exact: true }).click();
	await viewer.getByRole('option', { name: /Plan\.vsdx/u }).click();
	await expect(paper(page)).toContainText('Cloud drawing', { timeout: 30_000 });
	await expect(paper(page)).toContainText('Second shape');
	// Only File > Save is meant to store here; live-changes.spec.ts covers AutoSave.
	await page.evaluate(() =>
		(document.querySelector('visio-viewer') as VisioViewerElement).setLiveEnabled(false),
	);
	return cloud;
}

const edit = (page: Page, text: string) =>
	page.evaluate(async (value) => {
		const element = document.querySelector('visio-viewer') as VisioViewerElement;
		await element.controller.replacePlainText('1', '1', value);
	}, text);
const editState = (page: Page) =>
	page.evaluate(() => {
		const { edit: state } = (document.querySelector('visio-viewer') as VisioViewerElement)
			.controller.state;
		return { dirty: state.dirty, canUndo: state.canUndo };
	});
const save = async (page: Page) => (await downloadCopy(page.locator('visio-viewer'))).click();

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: a version is chosen for a shape both changed, and the drawing shows the result`, async ({
		page,
	}) => {
		const cloud = await openPlan(
			page,
			`${framework === 'vanilla' ? '/demo' : `/demo-${framework}`}/?sample=1`,
		);
		await edit(page, 'My text');
		await changeRemotely(cloud, (xml) =>
			xml.replace('Cloud drawing', 'Their text').replace('Second shape', 'Their second shape'),
		);
		await save(page);
		const conflict = saveConflict(page);
		await expect(conflict.dialog).toBeVisible({ timeout: 30_000 });

		// Keeping on editing leaves everything as it was.
		await conflict.keepEditing.click();
		await expect(conflict.dialog).toHaveCount(0);
		expect(await editState(page)).toEqual({ dirty: true, canUndo: true });
		expect(cloud.writes).toStrictEqual([]);

		await save(page);
		await conflict.action('choose').click();
		await expect(conflict.overlaps).toHaveCount(1);
		await conflict.overlaps.locator('input[value="mine"]').check();
		await conflict.apply.click();
		await expect.poll(() => editState(page)).toEqual({ dirty: false, canUndo: true });
		expect(cloud.writes).toStrictEqual(['mine']);
		await expect(paper(page)).toContainText('My text');
		await expect(paper(page)).toContainText('Their second shape');
		await expect(combinedNotice(page)).toBeVisible();
		const xml = await pageXml(cloud.items.get('mine')!.bytes);
		expect(xml).toContain('My text');
		expect(xml).toContain('Their second shape');

		// The undo steps are still there, and they are about the own edits alone.
		await page.evaluate(() =>
			(document.querySelector('visio-viewer') as VisioViewerElement).controller.undo(),
		);
		await expect(paper(page)).toContainText('Cloud drawing');
		await expect(paper(page)).toContainText('Their second shape');

		// The next save is an ordinary one, from the combined drawing.
		await edit(page, 'My later text');
		await save(page);
		await expect.poll(() => cloud.writes).toStrictEqual(['mine', 'mine']);
		await expect(combinedNotice(page)).toHaveCount(0);
		expect(await pageXml(cloud.items.get('mine')!.bytes)).toContain('Their second shape');
	});
