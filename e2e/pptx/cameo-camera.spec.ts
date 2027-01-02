/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * The live camera of a Cameo (Insert > Cameo) while its slide is edited: the thumbnails follow it, a
 * resize and a drag keep it on, another slide turns it off without breaking it, and its list picks
 * the camera. The page draws two cameras of its own: no test asks for a real one. The same in every
 * binding.
 */
import { expect, test } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';

import { fixture, loadDeckAt, openRibbonTab, resetTabSession, thumbnail } from './support/deck';
import { downloadBytes, downloadViaCard, openBackstageExport, PNG_CARD } from './support/exports';
import { nextPaint, selectSlide } from './support/render-ready';
import { SHOW_STAGE, shownSlideNumber, startPresenting, stopPresenting } from './support/show';

test.use({ viewport: { width: 1440, height: 900 } });

interface FakeCameras {
	/** The camera asked for by each request, `default` for none in particular. */
	asked: string[];
	/** Cameras that are on. */
	on: number;
	unplug: (id: string) => void;
}
type FakePage = Window & { cameras: FakeCameras };

async function fakeCameras(page: Page): Promise<void> {
	// For every window: the audience of Presenter View has its own.
	await page.context().addInitScript(() => {
		const plugged = new Map([
			['front', 'Front camera'],
			['desk', 'Desk camera'],
		]);
		const cameras: FakeCameras = { asked: [], on: 0, unplug: (id) => void plugged.delete(id) };
		(window as unknown as FakePage).cameras = cameras;
		const media = navigator.mediaDevices;
		media.enumerateDevices = async () =>
			[...plugged].map(([deviceId, label]) => ({
				...{ kind: 'videoinput' as const, groupId: '', toJSON: () => ({}) },
				...(cameras.asked.length ? { deviceId, label } : { deviceId: '', label: '' }),
			}));
		media.getUserMedia = async (constraints) => {
			const video = constraints?.video as MediaTrackConstraints | true;
			const wanted = video === true ? undefined : (video.deviceId as { exact: string }).exact;
			cameras.asked.push(wanted ?? 'default');
			if (wanted && !plugged.has(wanted)) throw new DOMException('', 'OverconstrainedError');
			const canvas = Object.assign(document.createElement('canvas'), { width: 640, height: 360 });
			const context = canvas.getContext('2d')!;
			const timer = setInterval(() => {
				context.fillStyle = wanted === 'desk' ? '#c00000' : '#00a000';
				context.fillRect(0, 0, 640, 360);
			}, 30);
			const stream = canvas.captureStream(30);
			const [track] = stream.getVideoTracks();
			const stop = track!.stop.bind(track);
			cameras.on += 1;
			track!.stop = () => {
				if (track!.readyState === 'live') cameras.on -= 1;
				clearInterval(timer);
				stop();
			};
			return stream;
		};
	});
}

const cameo = (page: Page) => page.locator('[data-pptx-viewport] pptx-ui-cameo-preview');
const button = (page: Page) => cameo(page).getByRole('button', { name: 'Cameo' });
/** The arrow of the list of cameras; its options are in the page while it is open. */
const arrow = (within: Locator) => within.getByRole('combobox', { name: 'Camera' });
const list = (within: Locator) => within.locator('pptx-ui-select');
const handles = (page: Page) =>
	page.locator('[data-pptx-viewport] [data-pptx-handle-kind="resize"]:visible');
const camerasOn = (page: Page) => page.evaluate(() => (window as unknown as FakePage).cameras.on);
const asked = (page: Page) => page.evaluate(() => (window as unknown as FakePage).cameras.asked);

async function insertCameo(page: Page): Promise<void> {
	await fakeCameras(page);
	await loadDeckAt(page, '/', fixture('designer.pptx'));
	await openRibbonTab(page, 'Record');
	await page.locator('[data-ribbon-control="record.camera.cameo"]').first().click();
	await page
		.locator('office-ui-dialog[open]')
		.getByRole('button', { name: 'Current Slide', exact: true })
		.click();
	await expect(cameo(page)).toHaveCount(1);
}

/** The middle of the picture, where its button is while the camera is off. */
async function middle(page: Page) {
	const box = (await cameo(page).boundingBox())!;
	return { x: box.x + box.width / 2, y: box.y + box.height / 2, box };
}

test('the slides pane and the slide sorter show the Cameo and its camera', async ({ page }) => {
	await insertCameo(page);
	const still = thumbnail(page, 1).locator('pptx-ui-cameo-still');
	await expect(still).toHaveCount(1);
	await expect(still.locator('img')).toHaveCount(0);
	await button(page).click();
	await expect(still.locator('img')).toHaveAttribute('src', /^data:image\/jpeg/);
	expect(await asked(page)).toEqual(['default']);

	await page
		.getByRole('button', { name: /slide sorter/iu })
		.first()
		.click();
	await expect(page.getByRole('heading', { name: /slide sorter/iu }).first()).toBeVisible();
	const stills = page.locator('pptx-ui-cameo-still img');
	await expect.poll(() => stills.count()).toBeGreaterThan(1);
	await page.keyboard.press('Escape');

	// Turned off: the thumbnail shows the placeholder again, as the slide does.
	await button(page).click();
	await expect(still.locator('img')).toHaveCount(0);
	expect(await camerasOn(page)).toBe(0);
});

test('the camera stays on while the Cameo is resized and dragged', async ({ page }) => {
	await insertCameo(page);
	await button(page).click();
	await expect(button(page)).toHaveAttribute('aria-pressed', 'true');
	const slide = (await page.locator('[aria-roledescription="slide"]').first().boundingBox())!;
	const drag = async (x: number, y: number, toX: number, toY: number) => {
		await page.mouse.move(x, y);
		await page.mouse.down();
		for (let step = 1; step <= 12; step += 1) {
			await page.mouse.move(x + ((toX - x) * step) / 12, y + ((toY - y) * step) / 12);
			await nextPaint(page);
			await expect(button(page)).toHaveAttribute('aria-pressed', 'true', { timeout: 1 });
		}
		await page.mouse.up();
	};
	const start = (await cameo(page).boundingBox())!;
	await drag(start.x + 1, start.y + 1, slide.x + 16, slide.y + 12);
	const large = (await cameo(page).boundingBox())!;
	expect(large.width).toBeGreaterThan(slide.width * 0.9);
	const x = large.x + large.width * 0.4;
	const y = large.y + large.height * 0.4;
	await drag(x, y, x + 60, y + 30);
	expect((await cameo(page).boundingBox())!.x - large.x).toBeGreaterThan(40);
	expect(await asked(page)).toEqual(['default']);
	expect(await camerasOn(page)).toBe(1);
});

test('the Cameo can be selected, moved and turned on again after another slide', async ({
	page,
}) => {
	await insertCameo(page);
	await button(page).click();
	await expect(button(page)).toHaveAttribute('aria-pressed', 'true');
	await selectSlide(page, 2);
	await expect.poll(() => camerasOn(page)).toBe(0);
	await selectSlide(page, 1);
	await expect(button(page)).toHaveAttribute('aria-pressed', 'false');
	await page.keyboard.press('Escape');
	await expect(handles(page)).toHaveCount(0);

	// The button is in the middle, where a picture is taken hold of.
	const { x, y, box } = await middle(page);
	await page.mouse.move(x, y);
	await page.mouse.down();
	await page.mouse.move(x - 60, y - 40, { steps: 6 });
	await page.mouse.up();
	await expect(handles(page)).not.toHaveCount(0);
	const moved = (await middle(page)).box;
	expect(box.x - moved.x).toBeGreaterThan(40);
	await expect(button(page)).toHaveAttribute('aria-pressed', 'false');

	await selectSlide(page, 2);
	await selectSlide(page, 1);
	await page.keyboard.press('Escape');
	await expect(handles(page)).toHaveCount(0);
	const again = await middle(page);
	const size = (await button(page).boundingBox())!;
	await page.mouse.click(size.x + size.width / 2, again.y);
	await expect(button(page)).toHaveAttribute('aria-pressed', 'true');
	await expect(handles(page)).not.toHaveCount(0);
});

test('the list of a Cameo picks the camera, which is remembered', async ({ page }) => {
	await insertCameo(page);
	await expect(list(cameo(page))).toHaveCount(0);
	await button(page).click();
	await expect(arrow(cameo(page))).toBeVisible();
	// By the keyboard, and the arrow keys stay with the list.
	const before = (await cameo(page).boundingBox())!;
	await button(page).focus();
	await page.keyboard.press('Tab');
	await expect(arrow(cameo(page))).toBeFocused();
	await page.keyboard.press('End');
	await expect(cameo(page).getByRole('option')).toHaveText([
		...['Default camera', 'Front camera', 'Desk camera'],
	]);
	await page.keyboard.press('Enter');
	await expect(cameo(page).getByRole('listbox')).toHaveCount(0);
	await expect(list(cameo(page))).toHaveJSProperty('value', 'desk');
	await expect.poll(() => asked(page)).toEqual(['default', 'desk']);
	await expect(button(page)).toHaveAttribute('aria-pressed', 'true');
	expect(await cameo(page).boundingBox()).toEqual(before);
	await expect.poll(() => camerasOn(page)).toBe(1);

	// The same camera in the next window, or the default one with a message when it is gone.
	const next = await page.context().newPage();
	await resetTabSession(page);
	await page.close();
	await insertCameo(next);
	await button(next).click();
	await expect.poll(() => asked(next)).toEqual(['desk']);
	await expect(list(cameo(next))).toHaveJSProperty('value', 'desk');
	await expect(button(next)).toHaveAttribute('aria-pressed', 'true');
	await button(next).click();
	await next.evaluate(() => (window as unknown as FakePage).cameras.unplug('desk'));
	await button(next).click();
	await expect(cameo(next).getByRole('status')).toContainText('not connected');
	await expect(button(next)).toHaveAttribute('aria-pressed', 'true');
	await expect.poll(() => asked(next)).toEqual(['desk', 'desk', 'default']);
});

/** The open list is whole, inside the window, and not scaled with the slide. */
async function expectReadable(page: Page, within: Locator): Promise<void> {
	const popup = within.getByRole('listbox');
	await expect(popup.getByRole('option')).toHaveCount(3);
	const box = (await popup.boundingBox())!;
	const [width, height] = await page.evaluate(() => [innerWidth, innerHeight]);
	expect(Math.min(box.x, box.y)).toBeGreaterThanOrEqual(0);
	expect(box.x + box.width).toBeLessThanOrEqual(width!);
	expect(box.y + box.height).toBeLessThanOrEqual(height!);
	const row = (await popup.getByRole('option').last().boundingBox())!;
	expect(row.height).toBeGreaterThan(18);
	expect(row.height).toBeLessThan(48);
	expect(await popup.evaluate((menu) => menu.scrollHeight - menu.clientHeight)).toBeLessThan(2);
}

test('the popup of the list is readable near the edge and keeps presses from the slide', async ({
	page,
}) => {
	await insertCameo(page);
	// Into the lower right corner, then closer than the window shows at once.
	const slide = (await page.locator('[aria-roledescription="slide"]').first().boundingBox())!;
	const { x, y, box } = await middle(page);
	await page.mouse.move(x, y);
	await page.mouse.down();
	await page.mouse.move(
		x + slide.x + slide.width - box.x - box.width,
		y + slide.y + slide.height - box.y - box.height,
		{ steps: 8 },
	);
	await page.mouse.up();
	await button(page).click();
	const look = (part: Locator) =>
		part.evaluate((node) => {
			const { backgroundColor, color, height } = getComputedStyle(node);
			return [backgroundColor, color, height];
		});
	expect(await look(arrow(cameo(page)))).toEqual(await look(button(page)));
	const zoom = page.getByRole('button', { name: /^zoom in$/iu }).first();
	for (const zoomed of [false, true]) {
		if (zoomed) for (let step = 0; step < 4; step += 1) await zoom.click();
		await arrow(cameo(page)).scrollIntoViewIfNeeded();
		await nextPaint(page);
		await arrow(cameo(page)).click();
		await expectReadable(page, cameo(page));
		await arrow(cameo(page)).click();
		await expect(cameo(page).getByRole('listbox')).toHaveCount(0);
	}

	await page.keyboard.press('Escape');
	await page.locator('[data-pptx-viewport]').first().focus();
	await page.keyboard.press('Escape');
	await expect(handles(page)).toHaveCount(0);
	// On the slide: the view may scroll to the arrow.
	const place = async () => {
		const own = (await cameo(page).boundingBox())!;
		const on = (await page.locator('[aria-roledescription="slide"]').first().boundingBox())!;
		return [own.x - on.x, own.y - on.y, own.width, own.height].map(Math.round);
	};
	const before = await place();
	await arrow(cameo(page)).click();
	await cameo(page).getByRole('option', { name: 'Desk camera' }).dblclick();
	await expect.poll(() => asked(page)).toEqual(['default', 'desk']);
	await nextPaint(page);
	await expect(handles(page)).toHaveCount(0);
	expect(await place()).toEqual(before);

	// Another slide takes the popup with it.
	await arrow(cameo(page)).click();
	await expect(cameo(page).getByRole('listbox')).toBeVisible();
	await selectSlide(page, 2);
	await expect(page.locator('pptx-ui-select[open]')).toHaveCount(0);
	await selectSlide(page, 1);
	await expect(cameo(page).getByRole('listbox')).toHaveCount(0);
});

/** Open the window of the audience from a running show. */
async function openAudience(page: Page): Promise<Page> {
	await page.mouse.move(720, 860);
	await page.mouse.move(721, 858);
	await page.locator('[data-pptx-present-control="presenter-view"]').first().click({ force: true });
	const popup = page.waitForEvent('popup');
	await page.locator('[data-pptx-presenter-control="audience"]').first().click({ force: true });
	const audience = await popup;
	await audience.locator(SHOW_STAGE).first().waitFor({ timeout: 60_000 });
	await expect.poll(() => shownSlideNumber(audience), { timeout: 30_000 }).toBe(1);
	return audience;
}

for (const view of ['full screen', 'audience window'] as const)
	test(`the list picks the camera in a slide show and keeps the slide (${view})`, async ({
		page,
	}) => {
		await insertCameo(page);
		await startPresenting(page);
		const show = view === 'full screen' ? page : await openAudience(page);
		const shown = show.locator(SHOW_STAGE).first().locator('pptx-ui-cameo-preview');
		const turnOn = shown.getByRole('button', { name: 'Cameo' });
		await turnOn.click();
		await arrow(shown).click();
		await expectReadable(show, shown);
		await shown.getByRole('option', { name: 'Desk camera' }).dblclick();
		await expect.poll(() => asked(show)).toEqual(['default', 'desk']);
		await expect(turnOn).toHaveAttribute('aria-pressed', 'true');
		await expect(arrow(shown)).toBeFocused();
		for (const key of ['ArrowDown', 'PageDown', 'End', 'Home', 'Enter'])
			await show.keyboard.press(key);
		await expect.poll(() => asked(show)).toEqual(['default', 'desk', 'default']);
		expect(await shownSlideNumber(show)).toBe(1);

		// The show can go on without this window being used: the popup goes with its slide.
		await arrow(shown).click();
		await expect(show.locator('pptx-ui-select[open]')).toHaveCount(1);
		if (view === 'full screen') {
			const remote = { key: 'PageDown', code: 'PageDown', bubbles: true, cancelable: true };
			await page.locator(SHOW_STAGE).first().dispatchEvent('keydown', remote);
		} else {
			const next = page.locator('[data-pptx-presenter-control="next"]').first();
			await next.click({ force: true });
		}
		await expect.poll(() => shownSlideNumber(show)).toBe(2);
		await expect(show.locator('pptx-ui-select[open]')).toHaveCount(0);
	});

test('the button in a slide show turns the camera on and keeps the slide', async ({ page }) => {
	await insertCameo(page);
	await startPresenting(page);
	const shown = page.locator('[data-pptx-presenting] pptx-ui-cameo-preview').first();
	await shown.getByRole('button', { name: 'Cameo' }).click();
	await expect(shown.getByRole('button', { name: 'Cameo' })).toHaveAttribute(
		'aria-pressed',
		'true',
	);
	expect(await shownSlideNumber(page)).toBe(1);
	await stopPresenting(page);
	// Never on without the editor showing it: a show on the editor's own stage leaves it on there.
	const isShown = async () => (await button(page).getAttribute('aria-pressed')) === 'true';
	await expect.poll(async () => (await camerasOn(page)) === Number(await isShown())).toBe(true);
});

test('a picture of the slide has the placeholder and not the camera', async ({ page }) => {
	await insertCameo(page);
	await button(page).click();
	await expect(thumbnail(page, 1).locator('pptx-ui-cameo-still img')).toHaveCount(1);
	const share = (await cameo(page).boundingBox())!;
	const slide = (await page.locator('[aria-roledescription="slide"]').first().boundingBox())!;
	const at = [
		(share.x + share.width / 4 - slide.x) / slide.width,
		(share.y + share.height / 4 - slide.y) / slide.height,
	];
	await openBackstageExport(page);
	const png = Buffer.from(await downloadBytes(await downloadViaCard(page, PNG_CARD)));
	const colour = await page.evaluate(
		async ({ data, at: [x, y] }) => {
			const image = await createImageBitmap(await (await fetch(data)).blob());
			const context = new OffscreenCanvas(image.width, image.height).getContext('2d')!;
			context.drawImage(image, 0, 0);
			return [...context.getImageData(x! * image.width, y! * image.height, 1, 1).data];
		},
		{ data: `data:image/png;base64,${png.toString('base64')}`, at },
	);
	// The camera of this page is plain green.
	expect(colour[1]! - colour[0]!).toBeLessThan(40);
});
