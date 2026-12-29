/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * The slides of a shared session that others changed, in every framework demo.
 *
 * The rules are shared and unit tested (`slide-changes-controller.ts`); this pins what a user sees
 * of them: the marker on the thumbnail, Review > Show Changes, that showing the slide or Mark All
 * as Read clears it, and that a change made while away is marked on the way back.
 */
import { expect, test } from '@playwright/test';
import type { BrowserContext, Page } from '@playwright/test';

import { openRibbonTab, ribbon, slideElements, thumbnail } from './support/deck';

const VIEWPORT = { width: 1440, height: 900 };

const marked = (page: Page) => page.locator('[data-pptx-slide-unread="changes"]:visible');
const markAll = (page: Page) =>
	ribbon(page)
		.getByRole('button', { name: /^Mark All as Read/u })
		.first();
const showChanges = (page: Page) =>
	ribbon(page)
		.getByRole('button', { name: /^Show Changes/u })
		.first();
const changes = (page: Page) => page.locator('[data-pptx-slide-change]');

/** A page of the other person: two people do not share what they have seen. */
async function otherPerson(context: BrowserContext): Promise<Page> {
	const page = await context.newPage();
	await page.addInitScript(() => {
		const open = indexedDB.open.bind(indexedDB);
		indexedDB.open = (name, version) =>
			open(name === 'ooxml-comment-read' ? `${name}-bob` : name, version);
		window.BroadcastChannel = class extends BroadcastChannel {
			constructor(name: string) {
				super(name === 'ooxml-comment-read:read' ? `${name}-bob` : name);
			}
		};
	});
	return page;
}

async function join(page: Page, room: string, params: Record<string, string>): Promise<void> {
	await page.goto(`/?${new URLSearchParams({ sameBrowser: room, ...params })}`);
	await expect(page.getByLabel('Same-browser collaboration', { exact: true })).toContainText(
		'synced: true',
		{ timeout: 30_000 },
	);
}

/** How many slide codes the person has on record: the first visit writes them all. */
const seenCodes = (page: Page) =>
	page.evaluate(async () => {
		// Opening a database that is not there yet would create it, empty, under the viewer.
		const databases = await indexedDB.databases();
		if (!databases.some(({ name }) => name === 'ooxml-comment-read-bob')) return 0;
		return new Promise<number>((resolve) => {
			const request = indexedDB.open('ooxml-comment-read');
			request.onerror = () => resolve(0);
			request.onsuccess = () => {
				const db = request.result;
				const store = db.objectStoreNames[0];
				if (!store) {
					db.close();
					resolve(0);
					return;
				}
				const count = db.transaction(store).objectStore(store).count();
				count.onsuccess = () => {
					db.close();
					resolve(count.result);
				};
			};
		});
	});

/** Moves the first object of a slide with the keyboard. */
async function changeSlide(page: Page, slide: number): Promise<void> {
	await thumbnail(page, slide).click();
	const target = slideElements(page).first();
	await target.click();
	await page.keyboard.press('ArrowDown');
}

test('a slide another person changed is marked and listed until it was seen', async ({
	browser,
	baseURL,
}, info) => {
	test.setTimeout(180_000);
	const context = await browser.newContext({ baseURL, viewport: VIEWPORT });
	const room = `changes-${info.project.name}-${Date.now()}`;
	try {
		const ann = await context.newPage();
		await join(ann, room, { name: 'Ann' });
		let bob = await otherPerson(context);
		await join(bob, room, { name: 'Bob', join: '1' });
		await expect.poll(() => seenCodes(bob), { timeout: 30_000 }).toBeGreaterThan(3);
		await openRibbonTab(bob, 'Review');
		// Nothing is new to someone who just arrived.
		await expect(showChanges(bob)).toBeEnabled();
		await expect(marked(bob)).toHaveCount(0);
		await expect(markAll(bob)).toBeDisabled();

		await changeSlide(ann, 2);
		await expect(marked(bob)).toHaveCount(1);
		await expect(thumbnail(bob, 2)).toHaveAccessibleDescription(/unread changes/u);
		await openRibbonTab(ann, 'Review');
		await expect(marked(ann)).toHaveCount(0);
		await expect(markAll(ann)).toBeDisabled();

		await showChanges(bob).click();
		await expect(changes(bob)).toHaveCount(1);
		await expect(changes(bob)).toContainText('Slide 2');
		await expect(changes(bob)).toContainText('Changed by Ann');
		await changes(bob).click();
		await expect(changes(bob)).toHaveCount(0);
		await expect(marked(bob)).toHaveCount(0);

		await thumbnail(bob, 1).click();
		await changeSlide(ann, 3);
		await expect(marked(bob)).toHaveCount(1);
		const before = await seenCodes(bob);
		await markAll(bob).click();
		await expect(marked(bob)).toHaveCount(0);
		await expect(markAll(bob)).toBeDisabled();

		// What was marked is written before the page goes away.
		await expect.poll(() => seenCodes(bob)).toBeGreaterThan(before);
		await bob.close();
		await changeSlide(ann, 2);
		bob = await otherPerson(context);
		await join(bob, room, { name: 'Bob', join: '1' });
		await expect(marked(bob)).toHaveCount(1);
		await expect(thumbnail(bob, 2)).toHaveAccessibleDescription(/unread changes/u);
	} finally {
		await context.close();
	}
});
