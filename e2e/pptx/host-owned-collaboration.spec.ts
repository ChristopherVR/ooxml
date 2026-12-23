/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/** Public host controls and real editor gestures over an external WebSocket session. */
import { readFile } from 'node:fs/promises';

import { expect, test } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';
import JSZip from 'jszip';
import { PptxHandler } from 'pptx-viewer-core';

import {
	editableDeck,
	otherPixel,
} from '../../src/core/pptx/__tests__/helpers/package-collaboration';
import { savedShapeGeometry, syncedShapeGeometry } from './support/collaboration-snapshot-geometry';
import { fixture } from './support/deck';
import {
	expectHostOwnedShell,
	hostOwnedSessionUrl,
	requireCustomHostShell,
	saveHostOwnedPresentation,
	waitForCollaborativeEditing,
	waitForHostEditing,
} from './support/host-owned-session';

const elements = (page: Page) => page.locator('[data-pptx-viewport] [data-pptx-element="true"]');
const state = (page: Page) => page.getByLabel('Host session state', { exact: true });
const shape = (page: Page, index = 6) =>
	page.locator(`[data-pptx-viewport] [data-element-id="ppt/slides/slide1.xml-shape-${index}"]`);

async function open(page: Page, room: string, extra: Record<string, string> = {}): Promise<void> {
	await page.goto(hostOwnedSessionUrl(room, extra));
	await expect(state(page)).toContainText('Host: connected', { timeout: 30_000 });
	await expect(elements(page).first()).toBeVisible({ timeout: 30_000 });
	await expectHostOwnedShell(page);
	await waitForHostEditing(page, extra);
	const headlessSave = page.getByRole('button', { name: 'Save shared snapshot', exact: true });
	if (await headlessSave.count()) {
		await expect(headlessSave).toBeEnabled({ timeout: 30_000 });
	}
}

async function identity(page: Page): Promise<string> {
	const text = await state(page).innerText();
	const client = /client: (\d+)/u.exec(text)?.[1];
	expect(client).toBeDefined();
	return client!;
}

async function updateCount(page: Page): Promise<number> {
	return Number(/updates: (\d+)/u.exec(await state(page).innerText())?.[1]);
}

async function box(target: Locator) {
	let value: Awaited<ReturnType<Locator['boundingBox']>> = null;
	await expect.poll(async () => (value = await target.boundingBox())).not.toBeNull();
	return value!;
}

async function center(target: Locator): Promise<{ x: number; y: number }> {
	const bounds = await box(target);
	return { x: bounds.x + bounds.width / 2, y: bounds.y + bounds.height / 2 };
}

async function drag(page: Page, target: Locator, dx: number, dy: number): Promise<void> {
	const initial = await center(target);
	await page.mouse.click(initial.x, initial.y);
	const { x, y } = await center(target);
	await page.mouse.move(x, y);
	await page.mouse.down();
	await page.mouse.move(x + dx, y + dy, { steps: 8 });
	await page.mouse.up();
}

async function geometry(target: Locator): Promise<number[]> {
	let bounds: number[] = [];
	await expect
		.poll(async () => {
			// Resolve and measure within one browser task so a remount cannot detach the measured node.
			bounds = await target.evaluateAll(([element]) => {
				if (!element) {
					return [];
				}
				const style = getComputedStyle(element);
				return [style.left, style.top, style.width, style.height].map(Number.parseFloat);
			});
			return bounds.length === 4 && bounds.every(Number.isFinite);
		})
		.toBe(true);
	return bounds;
}

async function samePosition(first: Locator, second: Locator): Promise<void> {
	// Inspector and read-only chrome change each peer's fit scale. Compare
	// actual rendered slide-space geometry, not unrelated viewport origins.
	await expect
		.poll(async () => {
			const a = await geometry(first);
			const b = await geometry(second);
			return Math.max(...a.map((value, index) => Math.abs(value - b[index])));
		})
		.toBeLessThan(0.05);
}

async function replaceText(page: Page, original: string, replacement: string): Promise<void> {
	await elements(page).filter({ hasText: original }).dblclick();
	const editor = page.locator('[data-inline-editor]').first();
	await expect(editor).toBeVisible();
	await editor.press('ControlOrMeta+A');
	await page.keyboard.type(replacement);
	await state(page).click();
}

function draftContains(page: Page, text: string): Promise<boolean> {
	return page
		.locator('[data-inline-editor], [data-pptx-viewport] [data-pptx-element="true"]')
		.evaluateAll(
			(nodes, expected) =>
				nodes.some((node) => {
					if (!(node instanceof HTMLElement) || !node.getClientRects().length) {
						return false;
					}
					if (getComputedStyle(node).visibility === 'hidden') {
						return false;
					}
					return (node instanceof HTMLTextAreaElement ? node.value : node.innerText).includes(
						expected,
					);
				}),
			text,
		);
}

async function saveSnapshot(
	page: Page,
	route: 'host' | 'file' = 'host',
	savedPath?: string,
): Promise<string> {
	let download;
	if (route === 'host') {
		const pending = page.waitForEvent('download');
		await page.getByRole('button', { name: 'Save shared snapshot', exact: true }).click();
		download = await pending;
	} else {
		download = await saveHostOwnedPresentation(page);
	}
	if (savedPath) {
		await download.saveAs(savedPath);
	}
	const path = savedPath ?? (await download.path());
	expect(path).not.toBeNull();
	return path!;
}

async function expectPaintedPackageMedia(surface: Locator): Promise<void> {
	await expect(surface).toBeVisible();
	await expect
		.poll(() =>
			surface.evaluate(async (root) => {
				const local = /^(?:blob:|data:image\/)/u;
				const images = [...root.querySelectorAll('img')].filter((img) => local.test(img.src));
				const picture = images.some((img) => img.naturalWidth === 1);
				// The fixture's ordinary picture is a single pixel; its distinct background is larger.
				let background = images.some((img) => img.naturalWidth > 1);
				if (!background) {
					for (const el of [root, ...root.querySelectorAll('[style*="background-image"]')]) {
						const url = /url\("((?:blob:|data:image\/)[^"]+)"\)/u.exec(
							getComputedStyle(el).backgroundImage,
						)?.[1];
						if (!url) continue;
						const image = new Image();
						image.src = url;
						await image.decode().catch(() => undefined);
						if ((background = image.naturalWidth > 1)) break;
					}
				}
				return { picture, background };
			}),
		)
		.toEqual({ picture: true, background: true });
}

/** Read the picture and inherited background through their relationships in the saved PPTX. */
async function expectSavedPackageMedia(file: string, background: Buffer): Promise<void> {
	const handler = new PptxHandler();
	try {
		const { slides } = await handler.load(Uint8Array.from(await readFile(file)).buffer);
		expect(slides).toHaveLength(2);
		for (const slide of slides) {
			const picture = slide.elements.find((element) => element.type === 'picture');
			const picturePath = picture?.imagePath;
			const backgroundPath = slide.backgroundImagePath;
			expect(picturePath).toBeTruthy();
			expect(backgroundPath).toBeTruthy();
			expect(picturePath).not.toBe(backgroundPath);
			const pictureBytes = await handler.getMediaArrayBuffer(picturePath!);
			const backgroundBytes = await handler.getMediaArrayBuffer(backgroundPath!);
			expect(Buffer.from(pictureBytes!)).toEqual(Buffer.from(otherPixel.split(',')[1]!, 'base64'));
			expect(Buffer.from(backgroundBytes!)).toEqual(background);
		}
	} finally {
		handler.dispose();
	}
}

test.use({ viewport: { width: 1440, height: 1000 } });

test.describe('host-owned collaboration', () => {
	test.setTimeout(90_000);

	test('keeps original pictures out of the overlay after the joiner renders and moves one', async ({
		page,
		browser,
		baseURL,
	}, info) => {
		const deck = await JSZip.loadAsync(await readFile(fixture('accessibility-images.pptx')));
		const media = await JSZip.loadAsync(await readFile(fixture('solution-explorer.pptx')));
		const png = await media.file('ppt/media/image24.png')!.async('nodebuffer');
		expect(png.length).toBeGreaterThan(256 * 1024);
		deck.file('ppt/media/image1.png', png);
		const body = await deck.generateAsync({ type: 'nodebuffer' });
		const room = `overlay-pictures-${info.project.name}-${Date.now()}`;
		const context = await browser.newContext({ baseURL });
		const peer = await context.newPage();
		const bytes = async (client: Page) =>
			Number(await state(client).getAttribute('data-room-bytes'));
		try {
			for (const client of [page, peer]) {
				await client.route('**/sample-deck.pptx', (route) => route.fulfill({ body }));
			}
			await open(page, room, { sample: '1', overlay: '1' });
			const initial = await bytes(page);
			expect(initial).toBeGreaterThan(0);
			expect(initial).toBeLessThan(1024);
			await open(peer, room, { name: 'Peer', overlay: '1' });
			for (const client of [page, peer]) {
				await waitForCollaborativeEditing(client);
				const images = elements(client).locator('img');
				await expect(images).toHaveCount(2);
				for (const image of await images.all()) {
					await expect(image).toBeVisible();
					await expect
						.poll(() => image.evaluate((img: HTMLImageElement) => img.naturalWidth))
						.toBeGreaterThan(1);
				}
				expect(await bytes(client)).toBe(initial);
			}
			const original = elements(page).first();
			const before = await center(original);
			await drag(peer, elements(peer).first(), 32, 24);
			await expect.poll(async () => (await center(original)).x).toBeGreaterThan(before.x + 5);
			await expect.poll(() => bytes(page)).toBeGreaterThan(initial);
			await expect.poll(async () => (await bytes(page)) === (await bytes(peer))).toBe(true);
			const edited = await bytes(page);
			expect(edited).toBeLessThan(16 * 1024);
			info.annotations.push({
				type: 'overlay bytes',
				description: `${initial} after render, ${edited} after move`,
			});
		} finally {
			await context.close();
		}
	});

	test('draws package-backed pictures and backgrounds on a new reader and saves a standalone deck', async ({
		page,
		browser,
		baseURL,
	}, info) => {
		test.skip(
			Boolean(info.project.metadata.headless),
			'These headless demos use custom renderers, not the stock building blocks tested by each binding.',
		);
		const media = await JSZip.loadAsync(await readFile(fixture('solution-explorer.pptx')));
		const background = await media.file('ppt/media/image24.png')!.async('nodebuffer');
		expect(background.length).toBeGreaterThan(256 * 1024);
		const body = Buffer.from(
			await editableDeck(2, `data:image/png;base64,${background.toString('base64')}`),
		);
		const secondContext = await browser.newContext({ baseURL });
		const readerContext = await browser.newContext({ baseURL });
		const second = await secondContext.newPage();
		const reader = await readerContext.newPage();
		const room = `package-pictures-${info.project.name}-${Date.now()}`;
		const mode = { packageBackedMedia: '1' };
		const thumbnails = (client: Page) => client.getByRole('button', { name: /^Go to slide \d+$/u });
		try {
			for (const client of [page, second, reader]) {
				await client.route('**/sample-deck.pptx', (route) => route.fulfill({ body }));
			}
			await Promise.all([
				open(page, room, { ...mode, intent: 'create', sample: '1' }),
				open(second, room, { ...mode, intent: 'create', sample: '1', name: 'Second editor' }),
			]);
			await open(reader, room, { ...mode, role: 'viewer', name: 'Reader' });
			for (const client of [page, second, reader]) {
				await expectPaintedPackageMedia(client.locator('[data-pptx-viewport]').first());
				await expect(thumbnails(client)).toHaveCount(2);
				for (const thumb of await thumbnails(client).all()) await expectPaintedPackageMedia(thumb);
				const size = Number(await state(client).getAttribute('data-room-bytes'));
				expect(size).toBeGreaterThan(0);
				expect(size).toBeLessThan(96 * 1024);
			}
			await waitForCollaborativeEditing(page);
			await replaceText(page, 'Title 1', 'Saved package-backed room');
			await expect(elements(reader).filter({ hasText: 'Saved package-backed room' })).toBeVisible();
			const saved = await saveSnapshot(page, 'file', info.outputPath('package-backed.pptx'));
			await expectSavedPackageMedia(saved, background);
			const standalone = await browser.newContext({ baseURL });
			try {
				const reopened = await standalone.newPage();
				await reopened.route('**/sample-deck.pptx', (route) => route.abort());
				await reopened.goto('/');
				await reopened.locator('#file-input').setInputFiles(saved);
				await expect(
					elements(reopened).filter({ hasText: 'Saved package-backed room' }),
				).toBeVisible();
				await expectPaintedPackageMedia(reopened.locator('[data-pptx-viewport]').first());
			} finally {
				await standalone.close();
			}
		} finally {
			await readerContext.close();
			await secondContext.close();
		}
	});

	test('publishes a startup deck when the host is synced before attachment', async ({
		page,
		browser,
		baseURL,
	}, info) => {
		const context = await browser.newContext({ baseURL });
		const peer = await context.newPage();
		const room = `external-ready-attach-${info.project.name}-${Date.now()}`;
		try {
			await open(page, room, { sample: '1', attachSynced: '1' });
			await expect(state(page)).toContainText('synced: true');
			await expect(state(page)).not.toContainText('updates: 0;');
			await replaceText(page, 'Product Overview', 'Seeded before peer attachment');
			await open(peer, room, { name: 'Peer', attachSynced: '1' });
			await expect(elements(peer)).toHaveCount(await elements(page).count());
			await expect(
				elements(peer).filter({ hasText: 'Seeded before peer attachment' }),
			).toBeVisible();
		} finally {
			await context.close();
		}
	});

	test('two create clients opening one empty room at once share a single deck', async ({
		browser,
		baseURL,
	}, info) => {
		test.skip(Boolean(info.project.metadata.headless), 'Counts the full viewer slide rail.');
		const thumbnails = (page: Page) => page.getByRole('button', { name: /^Go to slide \d+$/u });
		// The race needs both clients to find the room empty, so it does not happen on
		// every attempt; without the fix about three in four attempts doubled the deck.
		for (let attempt = 0; attempt < 3; attempt++) {
			const room = `external-seed-race-${info.project.name}-${Date.now()}-${attempt}`;
			const contexts = await Promise.all(
				[0, 1].map(() => browser.newContext({ baseURL, viewport: { width: 1440, height: 1000 } })),
			);
			try {
				const pages = await Promise.all(contexts.map((context) => context.newPage()));
				await Promise.all(
					pages.map((page, index) => open(page, room, { sample: '1', name: `Editor ${index}` })),
				);
				for (const page of pages) {
					// The sample deck has 7 slides; a doubled room shows 14.
					await expect(thumbnails(page)).toHaveCount(7);
				}
				await expect(elements(pages[0])).toHaveCount(await elements(pages[1]).count());
			} finally {
				await Promise.all(contexts.map((context) => context.close()));
			}
		}
	});

	test('waits beyond the built-in grace period for host readiness', async ({ page }, info) => {
		await open(page, `external-wait-${info.project.name}-${Date.now()}`, {
			sample: '1',
			paused: '1',
		});
		await expect(state(page)).toContainText('synced: false');
		const client = await identity(page);
		await page.waitForTimeout(3_500);
		await expect(state(page)).toContainText('updates: 0;');
		const before = await geometry(shape(page));
		await drag(page, shape(page), 45, 30);
		expect(await geometry(shape(page))).toEqual(before);
		const title = await box(elements(page).filter({ hasText: 'Product Overview' }));
		await page.mouse.dblclick(title.x + title.width / 2, title.y + title.height / 2);
		await expect(page.locator('[data-inline-editor]')).toHaveCount(0);
		await page.getByRole('button', { name: 'Resume readiness', exact: true }).click();
		await expect(state(page)).toContainText('synced: true');
		await expect(state(page)).not.toContainText('updates: 0;');
		expect(await identity(page)).toBe(client);
		await page.screenshot({ path: info.outputPath('ready-after-explicit-resume.png') });
	});

	test('disconnected editors stay read-only and receive peer edits on reconnect', async ({
		page,
		browser,
		baseURL,
	}, info) => {
		const context = await browser.newContext({ baseURL, viewport: { width: 1440, height: 1000 } });
		const peer = await context.newPage();
		const room = `external-reconnect-${info.project.name}-${Date.now()}`;
		try {
			await open(page, room, { sample: '1' });
			await open(peer, room, { name: 'Peer' });
			await expect(elements(peer)).toHaveCount(await elements(page).count());
			const client = await identity(page);
			await page.getByRole('button', { name: 'Disconnect session', exact: true }).click();
			await expect(state(page)).toContainText('Host: disconnected; synced: false');
			const before = await geometry(shape(page));
			await drag(page, shape(page), 45, 30);
			expect(await geometry(shape(page))).toEqual(before);
			const title = await box(elements(page).filter({ hasText: 'Product Overview' }));
			await page.mouse.dblclick(title.x + title.width / 2, title.y + title.height / 2);
			await expect(page.locator('[data-inline-editor]')).toHaveCount(0);
			await replaceText(peer, 'Product Overview', 'Peer changed while disconnected');
			await page.getByRole('button', { name: 'Reconnect session', exact: true }).click();
			await expect(state(page)).toContainText('Host: connected; synced: true');
			await expect(
				elements(page).filter({ hasText: 'Peer changed while disconnected' }),
			).toBeVisible();
			expect(await identity(page)).toBe(client);
			await drag(page, shape(page), 45, 30);
			await samePosition(shape(page), shape(peer));
			expect(await geometry(shape(page))).not.toEqual(before);
		} finally {
			await context.close();
		}
	});

	test('an active inline draft survives host readiness loss without a blur', async ({
		page,
		browser,
		baseURL,
	}, info) => {
		const context = await browser.newContext({ baseURL, viewport: { width: 1440, height: 1000 } });
		const peer = await context.newPage();
		const room = `external-active-draft-${info.project.name}-${Date.now()}`;
		const draft = 'Draft written before readiness paused';
		const blockedInput = 'UNREADY';
		try {
			await open(page, room, { sample: '1' });
			await open(peer, room, { name: 'Peer' });
			await expect(elements(peer)).toHaveCount(await elements(page).count());
			await elements(page).filter({ hasText: 'Product Overview' }).dblclick();
			const editor = page.locator('[data-inline-editor]').first();
			await expect(editor).toBeFocused();
			const pause = await box(page.getByRole('button', { name: 'Pause readiness', exact: true }));
			await page.mouse.move(pause.x + pause.width / 2, pause.y + pause.height / 2);
			await editor.press('ControlOrMeta+A');
			await page.keyboard.insertText('Draft written before ');
			await page.keyboard.insertText('readiness paused');
			// This host control preserves focus so blur cannot flush the draft first.
			// The second input may still be inside the live-patch throttle window.
			await page.mouse.down();
			await page.mouse.up();
			await expect(state(page)).toContainText('synced: false');
			await expect.poll(() => draftContains(page, draft)).toBe(true);
			await expect
				.poll(() =>
					page.locator('[data-inline-editor]').evaluateAll((nodes) =>
						nodes.every((node) => {
							if (node.closest('[inert]')) {
								return true;
							}
							if (node instanceof HTMLTextAreaElement || node instanceof HTMLInputElement) {
								return node.readOnly || node.disabled;
							}
							return node instanceof HTMLElement && !node.isContentEditable;
						}),
					),
				)
				.toBe(true);
			// Keep the browser's current focus: a real host readiness change must
			// stop further typing, even when an inline draft stays mounted.
			await page.keyboard.type(blockedInput);
			await expect.poll(() => draftContains(page, blockedInput)).toBe(false);
			await expect.poll(() => draftContains(page, draft)).toBe(true);
			await page.getByRole('button', { name: 'Resume readiness', exact: true }).click();
			await expect(state(page)).toContainText('synced: true');
			await state(page).click();
			await expect(elements(page).filter({ hasText: draft })).toBeVisible();
			await expect(elements(peer).filter({ hasText: draft })).toBeVisible();
			await expect(elements(page).filter({ hasText: blockedInput })).toHaveCount(0);
			await expect(elements(peer).filter({ hasText: blockedInput })).toHaveCount(0);
			const saved = await saveSnapshot(page, 'file', info.outputPath('active-draft.pptx'));
			const reopened = await context.newPage();
			await reopened.goto('/');
			await reopened.locator('#file-input').setInputFiles(saved);
			await expect(elements(reopened).filter({ hasText: draft })).toBeVisible({ timeout: 30_000 });
			await expect(elements(reopened).filter({ hasText: blockedInput })).toHaveCount(0);
		} finally {
			await context.close();
		}
	});

	test('separate peers exchange simultaneous moves and a real text edit', async ({
		page,
		browser,
		baseURL,
	}, info) => {
		const context = await browser.newContext({ baseURL, viewport: { width: 1440, height: 1000 } });
		const peer = await context.newPage();
		const room = `external-edits-${info.project.name}-${Date.now()}`;
		try {
			await open(page, room, { sample: '1' });
			await open(peer, room, { name: 'Peer' });
			await Promise.all([waitForCollaborativeEditing(page), waitForCollaborativeEditing(peer)]);
			await expect(elements(peer)).toHaveCount(await elements(page).count());
			const [beforeA] = await geometry(shape(page, 6));
			const [beforeB] = await geometry(shape(peer, 8));
			await Promise.all([drag(page, shape(page, 6), 45, 30), drag(peer, shape(peer, 8), 35, 25)]);
			await expect
				.poll(async () => (await geometry(shape(page, 6)))[0]! - beforeA!)
				.toBeGreaterThan(35);
			await expect
				.poll(async () => (await geometry(shape(peer, 8)))[0]! - beforeB!)
				.toBeGreaterThan(25);
			await samePosition(shape(page, 6), shape(peer, 6));
			await samePosition(shape(page, 8), shape(peer, 8));
			await Promise.all([
				replaceText(page, 'Product Overview', 'Shared browser edit'),
				replaceText(peer, 'Q2 2026', 'Peer text change'),
			]);
			await page.screenshot({ path: info.outputPath('editing-peer.png') });
			await peer.screenshot({ path: info.outputPath('receiving-peer.png') });
			await expect(elements(peer).filter({ hasText: 'Shared browser edit' })).toBeVisible();
			await expect(elements(page).filter({ hasText: 'Peer text change' })).toBeVisible();
		} finally {
			await context.close();
		}
	});

	test('remount keeps the host session alive and adopts edits received while unmounted', async ({
		page,
		browser,
		baseURL,
	}, info) => {
		const context = await browser.newContext({ baseURL, viewport: { width: 1440, height: 1000 } });
		const peer = await context.newPage();
		const room = `external-remount-${info.project.name}-${Date.now()}`;
		try {
			await open(page, room, { sample: '1' });
			await open(peer, room, { name: 'Peer' });
			await expect(elements(peer)).toHaveCount(await elements(page).count());
			const client = await identity(page);
			const before = await updateCount(page);
			await page.getByRole('button', { name: 'Unmount editor', exact: true }).click();
			await expect(elements(page)).toHaveCount(0);
			await expect(state(page)).toContainText('editor: unmounted');
			await drag(peer, shape(peer), 55, 35);
			await expect.poll(() => updateCount(page)).toBeGreaterThan(before);
			await expect(state(page)).toContainText('Host: connected; synced: true');
			await expect(state(page)).toContainText('host data: retained');
			await page.getByRole('button', { name: 'Remount editor', exact: true }).click();
			await expect(shape(page)).toBeVisible();
			expect(await identity(page)).toBe(client);
			await samePosition(shape(page), shape(peer));
			await page.screenshot({ path: info.outputPath('remounted-editor.png') });
		} finally {
			await context.close();
		}
	});

	for (const readOnly of [
		{
			name: 'read-only peers receive changes without publishing edits',
			role: 'viewer',
			editable: '1',
		},
		{
			name: 'host-disabled editing receives changes without enabling edits',
			role: 'collaborator',
			editable: '0',
		},
	]) {
		test(readOnly.name, async ({ page, browser, baseURL }, info) => {
			const context = await browser.newContext({
				baseURL,
				viewport: { width: 1440, height: 1000 },
			});
			const peer = await context.newPage();
			const room = `external-readonly-${readOnly.editable}-${info.project.name}-${Date.now()}`;
			try {
				await open(page, room, { sample: '1' });
				await open(peer, room, {
					name: 'Reader',
					role: readOnly.role,
					editable: readOnly.editable,
				});
				await expect(elements(peer)).toHaveCount(await elements(page).count());
				await expect
					.poll(async () => (await geometry(shape(peer))).every(Number.isFinite))
					.toBe(true);
				const before = await geometry(shape(peer));
				await drag(peer, shape(peer), 50, 30);
				expect(await geometry(shape(peer))).toEqual(before);
				const text = await box(elements(peer).filter({ hasText: 'Product Overview' }));
				// A read-only element may intentionally have pointer-events:none.
				// Send an actual user double-click, not a forced locator action.
				await peer.mouse.dblclick(text.x + text.width / 2, text.y + text.height / 2);
				await expect(peer.locator('[data-inline-editor]')).toHaveCount(0);
				await drag(page, shape(page), 55, 35);
				await samePosition(shape(page), shape(peer));
				await replaceText(page, 'Product Overview', 'Updated for read-only peer');
				await expect(
					elements(peer).filter({ hasText: 'Updated for read-only peer' }),
				).toBeVisible();
				await peer.screenshot({ path: info.outputPath('read-only-peer.png') });
				if (readOnly.editable === '0') {
					const elementId = 'ppt/slides/slide1.xml-shape-6';
					const model = await syncedShapeGeometry(peer, room, elementId);
					const path = await saveSnapshot(peer);
					const expected = await savedShapeGeometry(path, elementId, model);
					const reopened = await browser.newPage({
						baseURL,
						viewport: { width: 1440, height: 1000 },
					});
					try {
						await reopened.goto('/');
						await reopened.locator('#file-input').setInputFiles(path);
						await expect(
							elements(reopened).filter({ hasText: 'Updated for read-only peer' }),
						).toBeVisible({ timeout: 30_000 });
						// CSS serializes near-half values with less precision than the
						// synced model. Assert saved EMUs above, then exact parsed pixels.
						expect(await geometry(shape(reopened))).toEqual(expected);
						await reopened.screenshot({ path: info.outputPath('read-only-snapshot.png') });
					} finally {
						await reopened.close();
					}
				}
			} finally {
				await context.close();
			}
		});
	}

	for (const route of ['host', 'file'] as const) {
		test(`a collaborative ${route} save reopens with peer edits`, async ({
			page,
			browser,
			baseURL,
		}, info) => {
			const context = await browser.newContext({
				baseURL,
				viewport: { width: 1440, height: 1000 },
			});
			const peer = await context.newPage();
			const reopenedContext = await browser.newContext({
				baseURL,
				viewport: { width: 1440, height: 1000 },
			});
			const reopened = await reopenedContext.newPage();
			const room = `external-save-${info.project.name}-${Date.now()}`;
			try {
				await open(page, room, { sample: '1' });
				await open(peer, room, { name: 'Peer' });
				await expect(elements(peer)).toHaveCount(await elements(page).count());
				await replaceText(peer, 'Product Overview', 'Saved collaborative content');
				await expect(
					elements(page).filter({ hasText: 'Saved collaborative content' }),
				).toBeVisible();
				const path = await saveSnapshot(page, route);
				await reopened.goto('/');
				await reopened.locator('#file-input').setInputFiles(path);
				await expect(
					elements(reopened).filter({ hasText: 'Saved collaborative content' }),
				).toBeVisible({ timeout: 30_000 });
				await reopened.screenshot({ path: info.outputPath('reopened-snapshot.png') });
			} finally {
				await context.close();
				await reopenedContext.close();
			}
		});
	}

	test('the custom-shell slide rail navigates and syncs a slide added from it', async ({
		page,
		browser,
		baseURL,
	}, info) => {
		// Every binding's custom shell composes the exported rail beside its canvas.
		requireCustomHostShell();
		const context = await browser.newContext({ baseURL, viewport: { width: 1440, height: 1000 } });
		const peer = await context.newPage();
		const room = `external-shell-rail-${info.project.name}-${Date.now()}`;
		const rows = (target: Page) =>
			target.locator('[data-host-custom-shell] [data-pptx-chrome="slide-row"]');
		try {
			await open(page, room, { sample: '1' });
			await open(peer, room, { name: 'Peer' });
			const count = await rows(page).count();
			expect(count).toBeGreaterThan(1);
			await expect(rows(peer)).toHaveCount(count);
			await expect(rows(page).first().locator('[data-pptx-chrome="slide-frame"]')).toBeVisible();

			const firstSlideText = elements(page).filter({ hasText: 'Product Overview' });
			await expect(firstSlideText).toBeVisible();
			await rows(page).nth(1).click();
			await expect(rows(page).nth(1)).toHaveAttribute('aria-current', 'true');
			await expect(firstSlideText).toHaveCount(0);

			await page
				.locator('[data-host-custom-shell] [data-pptx-chrome="slide-footer"] button')
				.click();
			await expect(rows(page)).toHaveCount(count + 1);
			await expect(rows(peer)).toHaveCount(count + 1, { timeout: 30_000 });
		} finally {
			await context.close();
		}
	});

	test('custom-shell selections and cursors follow the receiver zoom exactly once', async ({
		page,
		browser,
		baseURL,
	}, info) => {
		requireCustomHostShell();
		const context = await browser.newContext({ baseURL, viewport: { width: 1280, height: 900 } });
		const peer = await context.newPage();
		const room = `external-shell-overlay-${info.project.name}-${Date.now()}`;
		try {
			await open(page, room, { sample: '1' });
			await open(peer, room, { name: 'Peer' });
			await page.getByLabel('Custom shell zoom', { exact: true }).selectOption('0.5');
			const target = elements(page).filter({ hasText: 'Product Overview' });
			const id = await target.getAttribute('data-element-id');
			expect(id).toBeTruthy();
			await target.click();
			const from = await box(target);
			// Sample a distinct pointer position after the click's presence update.
			// This case tests coordinates, not the cursor broadcast rate limit.
			await page.waitForTimeout(100);
			await page.mouse.move(from.x + from.width * 0.4, from.y + from.height * 0.5);
			const peerTarget = elements(peer).filter({ hasText: 'Product Overview' });
			const selection = peer.locator(`[data-pptx-remote-selection="${id}"]`);
			const cursor = peer.locator(`[data-pptx-remote-cursor="${await identity(page)}"]`);
			await expect(selection).toBeVisible();
			await expect(cursor).toBeVisible();
			let previousWidth: number | undefined;
			for (const scale of [0.5, 1, 1.5]) {
				await peer.getByLabel('Custom shell zoom', { exact: true }).selectOption(String(scale));
				await expect
					.poll(async () => {
						const expected = await box(peerTarget);
						const actual = await box(selection);
						const tip = await box(cursor);
						return Math.max(
							Math.abs(actual.x - expected.x),
							Math.abs(actual.y - expected.y),
							Math.abs(actual.width - expected.width),
							Math.abs(actual.height - expected.height),
							Math.abs(tip.x - (expected.x + expected.width * 0.4)),
							Math.abs(tip.y - (expected.y + expected.height * 0.5)),
						);
					})
					.toBeLessThan(3);
				const currentWidth = (await box(peerTarget)).width;
				if (previousWidth !== undefined) {
					expect(currentWidth).toBeGreaterThan(previousWidth);
				}
				previousWidth = currentWidth;
			}
		} finally {
			await context.close();
		}
	});
});
