/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright API */
import { randomUUID } from 'node:crypto';

import { expect, test } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';

import { ribbonTab, slideStage } from './support/deck';
import { waitForCollaborativeEditing } from './support/host-owned-session';
import { webrtcRoomPath } from './support/webrtc-room';

/**
 * A collaborator changes the slide background while this person hovers a Background Styles tile.
 * The hover is a preview: it is never sent, and ending it must leave the collaborator's change,
 * though both concern the same field. One framework-neutral spec, run on every binding.
 */
test.use({ viewport: { width: 1440, height: 900 } });

const background = (page: Page): Promise<string> =>
	slideStage(page).evaluate((node) => getComputedStyle(node).backgroundColor);

async function openStyles(page: Page): Promise<Locator> {
	await page.bringToFront();
	await ribbonTab(page, 'Design').click();
	const root = page.locator('[data-ribbon-control="design.variants.backgroundStyles"]');
	await root.locator('[data-ribbon-gallery]').first().click();
	await expect(root.locator('[data-gallery-item]')).toHaveCount(12);
	return root;
}

test('ending a background preview keeps the background a collaborator set meanwhile', async ({
	page,
}) => {
	const peer = await page.context().newPage();
	const room = `design-preview-${randomUUID()}`;
	try {
		for (const [index, person] of [page, peer].entries()) {
			// Only the first opens the deck, so that seeing it proves the second has joined the room.
			await person.goto(webrtcRoomPath(room, `${index ? '' : 'sample=1&'}name=Peer${index}&`));
			await slideStage(person).waitFor({ timeout: 30_000 });
			await expect(
				person.getByRole('status', { name: 'Collaboration: Connected', exact: true }),
			).toBeVisible({ timeout: 30_000 });
			await expect(
				person.locator('[data-pptx-viewport]').getByText('Product Overview').first(),
			).toBeVisible({ timeout: 30_000 });
			await waitForCollaborativeEditing(person);
		}
		const original = await background(page);
		await expect.poll(() => background(peer)).toBe(original);

		const mine = await openStyles(page);
		await mine.locator('[data-gallery-item="4"]').hover();
		await expect.poll(() => background(page)).not.toBe(original);
		const previewed = await background(page);

		const theirs = await openStyles(peer);
		expect(await background(peer)).toBe(original);
		await theirs.locator('[data-gallery-item="3"]').click();
		await expect.poll(() => background(peer)).not.toBe(original);
		const chosen = await background(peer);
		expect(chosen).not.toBe(previewed);

		await page.bringToFront();
		await page.waitForTimeout(500);
		await page.mouse.move(700, 600);
		await expect.poll(() => background(peer)).toBe(chosen);
		await expect.poll(() => background(page)).toBe(chosen);
		await page.waitForTimeout(1000);
		expect(await background(peer)).toBe(chosen);
	} finally {
		await peer.close();
	}
});
