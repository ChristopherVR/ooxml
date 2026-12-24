/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright support */
/** The sample deck in the OneDrive stand-in: opened in the viewer, and changed by somebody else. */
import { readFile } from 'node:fs/promises';

import { expect } from '@playwright/test';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';
import type { PowerPointViewerAPI } from 'pptx-viewer-shared';

import { loadDeck } from './deck';
import { ONEDRIVE_TEST_TOKEN, routeOneDriveGraph } from './onedrive-graph';
import type { OneDriveGraphDouble } from './onedrive-graph';

declare global {
	interface Window {
		/** Public component handle exposed by each development demo. */
		__pptxViewer: PowerPointViewerAPI;
	}
}

const EMU = 9525;
export const TITLE_SLIDE = 'ppt/slides/slide1.xml';
export const LAST_SLIDE = 'ppt/slides/slide7.xml';

/** Somebody else changes parts of the deck and stores it. */
export async function changeRemotely(
	cloud: OneDriveGraphDouble,
	changes: Record<string, (xml: string) => string>,
) {
	const file = cloud.files.get('mine')!;
	const zip = await JSZip.loadAsync(file.bytes);
	for (const [part, change] of Object.entries(changes)) {
		const before = await zip.file(part)!.async('string');
		const after = change(before);
		expect(after).not.toBe(before);
		zip.file(part, after);
	}
	cloud.storeRemotely(
		'mine',
		await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }),
	);
}
export const thankYou = (xml: string) => xml.replace('Thank you', 'Many thanks');
/** Moves the shape with `text` so that its left edge is at `x` pixels. */
export const moveTo = (text: string, x: number) => (xml: string) =>
	xml.replace(/<p:sp>.*?<\/p:sp>/gsu, (shape) =>
		shape.includes(`>${text}<`) ? shape.replace(/<a:off x="\d+"/u, `<a:off x="${x * EMU}"`) : shape,
	);

/** Opens the deck from OneDrive under File > Open, with AutoSave switched off if asked. */
export async function openReview(page: Page, { isLive = true } = {}): Promise<OneDriveGraphDouble> {
	const cloud = await routeOneDriveGraph(page, {
		mine: {
			name: 'Quarterly review.pptx',
			bytes: await readFile(new URL('../fixtures/sample-deck.pptx', import.meta.url)),
		},
	});
	await loadDeck(page);
	await page
		.getByRole('toolbar', { name: 'Presentation toolbar' })
		.getByRole('tab', { name: 'File', exact: true })
		.click();
	const backstage = page.getByRole('dialog', { name: 'File' });
	await backstage.locator('[data-pptx-backstage-nav-item]', { hasText: /^\s*Open\s*$/u }).click();
	await backstage.getByRole('tab', { name: 'OneDrive', exact: true }).click();
	await backstage.getByRole('button', { name: 'Sign in', exact: true }).click();
	const signIn = page.getByRole('dialog', { name: 'Connect OneDrive (demo)' });
	await signIn.getByLabel('Access token').fill(ONEDRIVE_TEST_TOKEN);
	await signIn.getByRole('button', { name: 'Continue', exact: true }).click();
	await backstage.getByRole('option', { name: /Quarterly review/iu }).click();
	await expect(backstage).toBeHidden({ timeout: 30_000 });
	await expect
		.poll(() => page.evaluate(() => window.__pptxViewer?.getSlideCount()), { timeout: 30_000 })
		.toBe(7);
	// The deck that was open has as many slides; this one is there once its live changes run.
	await expect(page.getByText('Saved to OneDrive', { exact: true }).first()).toBeVisible({
		timeout: 30_000,
	});
	if (!isLive) {
		await page.evaluate(() => window.__pptxViewer.setLiveEnabled(false));
	}
	return cloud;
}

export const lastSlideText = (page: Page) =>
	page.evaluate(() =>
		window.__pptxViewer
			.getSlide(6)!
			.elements.map((element) => ('text' in element ? element.text : ''))
			.join(' '),
	);
