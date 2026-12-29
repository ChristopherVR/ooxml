/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * Which comments the user has not read, and Review > Mark All as Read, in every framework demo.
 *
 * The rules are shared and unit tested (`comment-read-controller.ts`); this pins what a user sees
 * of them: the chip in the comments pane, the dot on the marker and on the thumbnail, the count on
 * the ribbon, and that what was read is remembered.
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { OTHER_SLIDE, THREAD_SLIDE, writeCommentReadDeck } from './support/comment-read-deck';
import {
	addCommentViaContextMenu,
	commentTextVisible,
	ensureCommentsListShowing,
} from './support/comments';
import { loadDeck, openRibbonTab, ribbon, slideElements, thumbnail } from './support/deck';

test.use({ viewport: { width: 1440, height: 900 } });

const QUESTION = 'Is this the final date?';

const markAll = (page: Page) =>
	ribbon(page)
		.getByRole('button', { name: /^Mark All as Read/u })
		.first();
const unreadCount = (page: Page) => ribbon(page).locator('[data-ribbon-control$="markAllRead"]');
const chips = (page: Page) => page.locator('[data-pptx-comment-unread] .pptx-comment-new:visible');
const unreadMarker = (page: Page) =>
	page.locator('[data-pptx-viewport] [data-pptx-comment-marker][data-pptx-comment-unread]');
const unreadSlides = (page: Page) => page.locator('[data-pptx-slide-unread]:visible');

/** Slide 1 has no comments, so nothing is read before the test goes to another slide. */
async function openDeck(page: Page, path: string, unread = 3): Promise<void> {
	await loadDeck(page, path);
	await openRibbonTab(page, 'Review');
	if (unread > 0) {
		await expect(unreadCount(page)).toHaveAttribute('badge', String(unread));
	}
}

test('comments of others are new until their slide was seen, also after a reload', async ({
	page,
}, info) => {
	const deck = await writeCommentReadDeck(info.outputPath('comments.pptx'));
	await openDeck(page, deck);
	await expect(unreadSlides(page)).toHaveCount(2);
	await expect(thumbnail(page, THREAD_SLIDE)).toHaveAccessibleDescription(/unread comments/u);
	await expect(thumbnail(page, 1)).toHaveAccessibleDescription('');
	// The dot is under the slide's number, which is on the right in a right-to-left page.
	const dotEdge = (dir: string) =>
		unreadSlides(page)
			.first()
			.evaluate((slide, value) => {
				document.documentElement.dir = value;
				const { left, right } = getComputedStyle(slide, '::after');
				document.documentElement.dir = '';
				return parseFloat(left) < parseFloat(right) ? 'left' : 'right';
			}, dir);
	expect(await dotEdge('ltr')).toBe('left');
	expect(await dotEdge('rtl')).toBe('right');

	await thumbnail(page, THREAD_SLIDE).click();
	await ensureCommentsListShowing(page, QUESTION);
	// The comment and its reply say so, and keep saying it while the user is on the slide.
	await expect(chips(page)).toHaveCount(2);
	await expect(unreadMarker(page)).toHaveCount(1);
	await expect(unreadMarker(page)).toHaveAccessibleDescription('Unread comment');
	await expect(unreadCount(page)).toHaveAttribute('badge', '1');
	await expect(chips(page)).toHaveCount(2);
	await expect(unreadSlides(page)).toHaveCount(1);

	// No text of the pane is under its Close button.
	const pane = page.locator('[data-pptx-comments-panel]:visible').first();
	expect(
		await pane.evaluate((panel) => {
			const close = panel.querySelector('[data-pptx-comment-close]')!.getBoundingClientRect();
			const walker = document.createTreeWalker(panel, NodeFilter.SHOW_TEXT);
			const under: string[] = [];
			const range = document.createRange();
			for (let node = walker.nextNode(); node; node = walker.nextNode()) {
				range.selectNodeContents(node);
				const box = range.getBoundingClientRect();
				if (
					node.textContent!.trim() &&
					box.right > close.left &&
					box.left < close.right &&
					box.bottom > close.top &&
					box.top < close.bottom
				) {
					under.push(node.textContent!.trim());
				}
			}
			return under;
		}),
	).toStrictEqual([]);

	await thumbnail(page, 1).click();
	await thumbnail(page, THREAD_SLIDE).click();
	await expect.poll(() => commentTextVisible(page, QUESTION)).toBe(true);
	await expect(chips(page)).toHaveCount(0);
	await expect(unreadMarker(page)).toHaveCount(0);

	await openDeck(page, deck, 1);
	await expect(unreadSlides(page)).toHaveCount(1);
	await expect(thumbnail(page, OTHER_SLIDE)).toHaveAccessibleDescription(/unread comments/u);
});

test('Mark All as Read clears every mark from the keyboard and changes nothing', async ({
	page,
}, info) => {
	const deck = await writeCommentReadDeck(info.outputPath('comments.pptx'));
	await openDeck(page, deck);
	await thumbnail(page, THREAD_SLIDE).click();
	await ensureCommentsListShowing(page, QUESTION);
	await expect(chips(page)).toHaveCount(2);

	await markAll(page).focus();
	await page.keyboard.press('Enter');
	await expect(chips(page)).toHaveCount(0);
	await expect(unreadMarker(page)).toHaveCount(0);
	await expect(unreadSlides(page)).toHaveCount(0);
	await expect(markAll(page)).toBeDisabled();
	await expect(page.getByRole('button', { name: /^undo/iu }).first()).toBeDisabled();
	// The command that had the focus is off now: the focus is on another one, not lost.
	await expect
		.poll(() =>
			page.evaluate(() => document.activeElement?.closest('[data-ribbon-control]') !== null),
		)
		.toBe(true);

	await openDeck(page, deck, 0);
	await expect(markAll(page)).toBeDisabled();
	await expect(unreadSlides(page)).toHaveCount(0);
});

test('a comment is new for the other person in a session, not for its author', async ({
	browser,
	baseURL,
}, info) => {
	test.setTimeout(120_000);
	const context = await browser.newContext({ baseURL, viewport: { width: 1440, height: 900 } });
	const ann = await context.newPage();
	const bob = await context.newPage();
	// Two people do not share what they have read, but two pages of one browser would.
	await bob.addInitScript(() => {
		const open = indexedDB.open.bind(indexedDB);
		indexedDB.open = (name, version) =>
			open(name === 'ooxml-comment-read' ? `${name}-bob` : name, version);
		window.BroadcastChannel = class extends BroadcastChannel {
			constructor(name: string) {
				super(name === 'ooxml-comment-read:read' ? `${name}-bob` : name);
			}
		};
	});
	const room = `unread-${info.project.name}-${Date.now()}`;
	const join = async (page: Page, params: Record<string, string>) => {
		await page.goto(`/?${new URLSearchParams({ sameBrowser: room, ...params })}`);
		await expect(page.getByLabel('Same-browser collaboration', { exact: true })).toContainText(
			'synced: true',
			{ timeout: 30_000 },
		);
	};
	try {
		await join(ann, { name: 'Ann' });
		await join(bob, { name: 'Bob', join: '1' });
		await openRibbonTab(bob, 'Review');
		await expect(markAll(bob)).toBeDisabled();
		// Bob looks at another slide, so the comment stays unread until he goes back.
		await thumbnail(bob, 2).click();

		const title = slideElements(ann).filter({ hasText: 'Product Overview' }).first();
		await addCommentViaContextMenu(ann, title, 'Shorter title?');
		await expect(unreadCount(bob)).toHaveAttribute('badge', '1');
		await expect(thumbnail(bob, 1)).toHaveAccessibleDescription(/unread comments/u);
		await openRibbonTab(ann, 'Review');
		await expect(markAll(ann)).toBeDisabled();
		await expect(chips(ann)).toHaveCount(0);

		await openRibbonTab(bob, 'Review');
		await markAll(bob).click();
		await expect(markAll(bob)).toBeDisabled();
		await expect(unreadSlides(bob)).toHaveCount(0);
	} finally {
		await context.close();
	}
});

test('what one tab has read, another of the same person shows as read at once', async ({
	context,
	page,
}, info) => {
	const deck = await writeCommentReadDeck(info.outputPath('comments.pptx'));
	await openDeck(page, deck);
	const second = await context.newPage();
	await openDeck(second, deck);

	await markAll(second).click();
	await expect(markAll(page)).toBeDisabled();
	await expect(unreadSlides(page)).toHaveCount(0);
});
