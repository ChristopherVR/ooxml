import { createRequire } from 'node:module';
import { expect, test } from '@playwright/test';
import type { TeamsApp } from '../../src/ui/src/teams/app/teams-app';

const coreRequire = createRequire(new URL('../../src/ui/package.json', import.meta.url));
const { PptxHandler } = coreRequire(
	'ooxml-core/pptx',
) as typeof import('../../src/core/dist/pptx/index');

// A .pptx shared in a channel opens in the reading view, drawn by the shared PowerPoint DOM
// renderer of ooxml-ui/pptx/dom (its stage is `.pptxv-stage`).
test('a .pptx attachment opens the reading view over the shared slide stage', async ({ page }) => {
	test.setTimeout(120_000);
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	const { handler, createSlide } = await PptxHandler.create();
	const slides = ['Opening slide', 'Middle slide', 'Closing slide'].map((title) =>
		createSlide('Blank').addText(title, { x: 40, y: 40, width: 600, height: 100 }).build(),
	);
	let bytes: Buffer;
	try {
		bytes = Buffer.from(new Uint8Array(await handler.save(slides)));
	} finally {
		handler.dispose();
	}
	await page.route('**/content/Keyboard.pptx', (route) => route.fulfill({ body: bytes }));
	await page.goto(`/?local=1&name=Ada&room=pptx-attachment-${Date.now()}`);
	await expect(page.getByRole('heading', { name: '# General', exact: true })).toBeVisible({
		timeout: 15_000,
	});
	await page.locator('teams-app').evaluate((element) => {
		const client = (element as TeamsApp).client!;
		client.workspace.chat.post(client.getState().selectedChannelId, {
			text: 'Slides for review',
			attachments: [
				{ name: 'Keyboard.pptx', kind: 'pptx', url: `${location.origin}/content/Keyboard.pptx` },
			],
		});
	});
	await page.getByRole('button', { name: 'Open Keyboard.pptx', exact: true }).click();
	const preview = page.locator('teams-presentation-preview');
	await expect(page.getByRole('status').filter({ hasText: 'Slide 1 of 3' })).toBeVisible({
		timeout: 90_000,
	});
	const stage = preview.locator('.pptxv-stage');
	await expect(stage).toHaveCount(1);
	await expect(stage).toHaveAttribute('aria-roledescription', 'slide');
	await expect(preview.getByRole('region', { name: 'Slide 1', exact: true })).toContainText(
		'Opening slide',
	);
	expect(await stage.evaluate((node) => node.childElementCount)).toBeGreaterThan(0);
	await page.getByRole('button', { name: 'Next slide', exact: true }).click();
	await expect(preview.getByRole('region', { name: 'Slide 2', exact: true })).toBeVisible();
	await expect(stage).toHaveCount(1);

	const viewerNav = preview.getByRole('navigation', { name: 'Slide navigation', exact: true });
	const previous = viewerNav.getByRole('button', { name: 'Previous slide', exact: true });
	const next = viewerNav.getByRole('button', { name: 'Next slide', exact: true });
	await previous.focus();
	await page.keyboard.press('Enter');
	await expect(preview.getByRole('region', { name: 'Slide 1', exact: true })).toBeVisible();
	await expect(previous).toBeDisabled();
	await expect(previous).toBeFocused();
	await page.keyboard.press('Enter');
	await expect(preview.getByRole('status')).toHaveText('Slide 1 of 3');
	await page.keyboard.press('Tab');
	await expect(next).toBeFocused();
	for (let slide = 2; slide <= 3; slide++) {
		await page.keyboard.press('Enter');
		await expect(
			preview.getByRole('region', { name: `Slide ${slide}`, exact: true }),
		).toBeVisible();
	}
	await expect(next).toBeDisabled();
	await expect(next).toBeFocused();
	await page.keyboard.press('Space');
	await expect(preview.getByRole('status')).toHaveText('Slide 3 of 3');
	const canvas = preview.getByRole('group', { name: 'Slide navigation canvas', exact: true });
	await page.keyboard.press('Tab');
	await expect(canvas).toBeFocused();
	await page.keyboard.press('ArrowLeft');
	await expect(preview.getByRole('status')).toHaveText('Slide 2 of 3');
	await expect(canvas).toBeFocused();
	await page.getByRole('button', { name: 'Close preview', exact: true }).click();
	await expect(preview).toHaveCount(0);
	expect(errors).toEqual([]);
});
