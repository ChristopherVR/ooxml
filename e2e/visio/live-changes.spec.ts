/**
 * An open OneDrive drawing while somebody else stores changes of it, in every demo binding: they
 * appear without moving the selection or the undo steps, and the own edits are stored without
 * File > Save. Graph is a test-only stand-in; the demos run the real client.
 */
import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { openDemo } from './demo-page';
import { createVsdxFixture } from './fixture.mjs';
import { fileBackstage } from './ribbon';
import {
	ONEDRIVE_TEST_TOKEN,
	routeOneDriveGraph,
	type OneDriveGraphDouble,
} from './support/onedrive-graph';

type VisioViewerElement = HTMLElementTagNameMap['visio-viewer'];
const PAGE = /^visio\/pages\/page(?!s\.xml)[^/]*\.xml$/u;
const paper = (page: Page) => page.locator('visio-viewer svg.paper');
const shape = (page: Page, id: string) => paper(page).locator(`[data-shape-id="${id}"]`).first();
const autosave = (page: Page) =>
	page.locator('visio-viewer office-ui-title-bar').getByRole('switch', { name: 'AutoSave' });

async function rewrite(bytes: Buffer, change: (xml: string) => string): Promise<Buffer> {
	const zip = await JSZip.loadAsync(bytes);
	const part = zip.file(PAGE)[0]!;
	const before = await part.async('string');
	const after = change(before);
	expect(after).not.toBe(before);
	zip.file(part.name, after);
	return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
async function stored(cloud: OneDriveGraphDouble): Promise<string> {
	const zip = await JSZip.loadAsync(cloud.items.get('mine')!.bytes);
	return zip.file(PAGE)[0]!.async('string');
}

/** Two shapes: the fixture's own, and one below it. */
const twoShapes = async () =>
	rewrite(await createVsdxFixture('Cloud drawing'), (xml) => {
		const first = /<Shape .*<\/Shape>/u.exec(xml)![0];
		const second = first
			.replace('ID="1" NameU="Import test"', 'ID="2" NameU="Second"')
			.replace('N="PinY" V="7"', 'N="PinY" V="4"')
			.replace('Cloud drawing', 'Second shape');
		return xml.replace(first, first + second);
	});

async function openPlan(page: Page, path: string, driveId?: string): Promise<OneDriveGraphDouble> {
	const cloud = await routeOneDriveGraph(page, {
		mine: { name: 'Plan.vsdx', bytes: await twoShapes(), ...(driveId ? { driveId } : {}) },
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
	await expect(paper(page)).toContainText('Second shape', { timeout: 30_000 });
	await expect(autosave(page)).toBeChecked();
	return cloud;
}

/** The browser is told it is online again, on which the file is looked at without the usual wait. */
const look = (page: Page) => page.evaluate(() => void window.dispatchEvent(new Event('online')));
const edit = (page: Page, id: string, text: string) =>
	page.evaluate(
		([shapeId, value]) => {
			const { controller } = document.querySelector('visio-viewer') as VisioViewerElement;
			return controller.replacePlainText('1', shapeId!, value!);
		},
		[id, text],
	);
const state = (page: Page) =>
	page.evaluate(() => {
		const { state: now } = (document.querySelector('visio-viewer') as VisioViewerElement)
			.controller;
		return {
			dirty: now.edit.dirty,
			canUndo: now.edit.canUndo,
			selected: now.selectedShapes.map(({ id }) => id),
			zoom: now.zoom,
		};
	});

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: both people's changes are in the open drawing and in the file`, async ({
		page,
	}) => {
		const cloud = await openPlan(
			page,
			`${framework === 'vanilla' ? '/demo' : `/demo-${framework}`}/?sample=1`,
		);
		await shape(page, '1').click();
		await expect.poll(() => state(page)).toMatchObject({ selected: ['1'] });
		const { zoom } = await state(page);

		// Nobody asks for it: the usual look at the file finds the change.
		await cloud.changeByOthers('mine', (bytes) =>
			rewrite(bytes, (xml) => xml.replace('Second shape', 'Their second shape')),
		);
		await expect(paper(page)).toContainText('Their second shape', { timeout: 40_000 });
		expect(await state(page)).toEqual({ dirty: false, canUndo: false, selected: ['1'], zoom });
		expect(cloud.writes).toStrictEqual([]);
		// The keyboard is still on the shape that was selected.
		await page.keyboard.press('ArrowRight');
		await expect.poll(() => state(page)).toMatchObject({ canUndo: true, selected: ['1'] });

		await edit(page, '1', 'My text');
		await expect.poll(() => cloud.writes.length, { timeout: 30_000 }).toBeGreaterThan(0);
		await expect.poll(() => state(page), { timeout: 30_000 }).toMatchObject({ dirty: false });
		await expect.poll(() => stored(cloud)).toContain('My text');
		expect(await stored(cloud)).toContain('Their second shape');
		await expect(page.locator('visio-viewer office-ui-title-bar')).toContainText(
			'Saved to OneDrive',
		);

		// Undo takes back the own edit only.
		await page.evaluate(() =>
			(document.querySelector('visio-viewer') as VisioViewerElement).controller.undo(),
		);
		await expect(paper(page)).toContainText('Cloud drawing');
		await expect(paper(page)).toContainText('Their second shape');
	});

test('text that is being typed is left alone, and the change comes after it', async ({ page }) => {
	const cloud = await openPlan(page, '/demo/?sample=1');
	await shape(page, '1').dblclick();
	await page.keyboard.press('ControlOrMeta+a');
	await page.keyboard.type('Half a sen');
	await cloud.changeByOthers('mine', (bytes) =>
		rewrite(bytes, (xml) => xml.replace('Second shape', 'Their second shape')),
	);
	await look(page);
	await page.waitForTimeout(3_000);
	await expect(paper(page)).not.toContainText('Their second shape');
	await page.keyboard.type('tence');
	await page.keyboard.press('Escape');
	await expect(paper(page)).toContainText('Their second shape', { timeout: 30_000 });
	await expect(paper(page)).toContainText('Half a sentence');
	await expect.poll(() => stored(cloud), { timeout: 30_000 }).toContain('Half a sentence');
	expect(await stored(cloud)).toContain('Their second shape');
});

test('edits wait while another app has the file open', async ({ page }) => {
	const cloud = await openPlan(page, '/demo/?sample=1');
	const viewer = page.locator('visio-viewer');
	cloud.lock(true);
	await edit(page, '1', 'My text');
	await expect(viewer.locator('office-ui-message-bar')).toContainText('in use in another app', {
		timeout: 30_000,
	});
	await expect(viewer.locator('office-ui-title-bar')).toContainText('Waiting to save');
	expect(cloud.writes).toStrictEqual([]);
	expect(await state(page)).toMatchObject({ dirty: true });
	// What the other app stores arrives all the same.
	await cloud.changeByOthers('mine', (bytes) =>
		rewrite(bytes, (xml) => xml.replace('Second shape', 'Their second shape')),
	);
	await look(page);
	await expect(paper(page)).toContainText('Their second shape', { timeout: 30_000 });
	await expect(paper(page)).toContainText('My text');
	cloud.lock(false);
	await expect.poll(() => state(page), { timeout: 60_000 }).toMatchObject({ dirty: false });
	await expect(viewer.locator('office-ui-message-bar')).toHaveCount(0);
	const xml = await stored(cloud);
	expect(xml).toContain('My text');
	expect(xml).toContain('Their second shape');
});

test('the switch is used with the keyboard and stops both directions', async ({ page }) => {
	const cloud = await openPlan(page, '/demo/?sample=1');
	await autosave(page).focus();
	await page.keyboard.press('Space');
	await expect(autosave(page)).not.toBeChecked();
	await expect(autosave(page)).toBeFocused();
	await edit(page, '1', 'My text');
	await cloud.changeByOthers('mine', (bytes) =>
		rewrite(bytes, (xml) => xml.replace('Second shape', 'Their second shape')),
	);
	await look(page);
	await page.waitForTimeout(3_500);
	await expect(paper(page)).not.toContainText('Their second shape');
	expect(cloud.writes).toStrictEqual([]);
	await page.keyboard.press('Space');
	await expect(autosave(page)).toBeChecked();
	await expect(paper(page)).toContainText('Their second shape', { timeout: 30_000 });
	await expect.poll(() => state(page), { timeout: 30_000 }).toMatchObject({ dirty: false });
	expect(await stored(cloud)).toContain('My text');
});

test('a read-only drawing receives changes and stores nothing', async ({ page }) => {
	const cloud = await openPlan(page, '/demo/?sample=1', 'colleague-drive');
	await cloud.changeByOthers('mine', (bytes) =>
		rewrite(bytes, (xml) => xml.replace('Second shape', 'Their second shape')),
	);
	await look(page);
	await expect(paper(page)).toContainText('Their second shape', { timeout: 30_000 });
	expect(cloud.writes).toStrictEqual([]);
});
