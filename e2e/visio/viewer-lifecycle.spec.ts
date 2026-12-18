import { expect, test, type Locator, type Page } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { openDemo } from './demo-page';
import { createVsdxFixture } from './fixture.mjs';

type Probe = Window & { removedViewer?: WeakRef<HTMLElement> };

/** A viewer of the probe's own, apart from the demo's (which the demo page holds on to). */
async function addViewer(page: Page): Promise<Locator> {
	const bytes = [...(await createVsdxFixture('Lifecycle'))];
	await page.evaluate(async (data) => {
		const viewer = document.createElement('visio-viewer') as VisioViewerElement;
		viewer.id = 'probe';
		viewer.style.cssText = 'position:fixed;inset:0;z-index:9999;display:block';
		document.body.append(viewer);
		await viewer.load(new Uint8Array(data), 'lifecycle.vsdx');
	}, bytes);
	const probe = page.locator('#probe');
	await expect(probe.locator('svg.paper')).toBeVisible();
	return probe;
}

const removeViewer = (probe: Locator) =>
	probe.evaluate((element) => {
		(window as Probe).removedViewer = new WeakRef(element as HTMLElement);
		element.remove();
	});

/** Forces collection until the removed viewer is gone. */
async function expectCollected(page: Page) {
	const session = await page.context().newCDPSession(page);
	await expect
		.poll(async () => {
			await session.send('HeapProfiler.collectGarbage');
			return page.evaluate(() => (window as Probe).removedViewer!.deref() === undefined);
		})
		.toBe(true);
}

const shapeCount = (probe: Locator) =>
	probe.evaluate((element) => (element as VisioViewerElement).document!.pages[0]!.shapes.length);

const duplicate = (probe: Locator) =>
	probe.evaluate(async (element) => {
		const viewer = element as VisioViewerElement;
		viewer.selectAll();
		await viewer.duplicateSelection();
	});

test('an edited viewer is collected once removed', async ({ page }) => {
	await openDemo(page);
	const probe = await addViewer(page);
	await duplicate(probe);
	expect(await shapeCount(probe)).toBe(2);
	await probe.evaluate((element) => (element as VisioViewerElement).undo());
	expect(await shapeCount(probe)).toBe(1);
	await removeViewer(probe);
	await expectCollected(page);
});

test('a viewer removed with its context menu open is collected', async ({ page }) => {
	await openDemo(page);
	const probe = await addViewer(page);
	await probe.locator('svg.paper').click({ button: 'right' });
	await expect(probe.locator('[data-context-menu]:visible').first()).toBeVisible();
	await removeViewer(probe);
	await expectCollected(page);
});

test('a viewer removed with the File tab open is collected', async ({ page }) => {
	await openDemo(page);
	const probe = await addViewer(page);
	await probe.evaluate((element) => (element as VisioViewerElement).openBackstage('info'));
	await expect(probe.locator('office-ui-backstage')).toBeVisible();
	await removeViewer(probe);
	await expectCollected(page);
});

for (const pause of [0, 50])
	test(`a viewer put back ${pause ? 'later' : 'in the same task'} keeps its drawing and undo history`, async ({
		page,
	}) => {
		await openDemo(page);
		const probe = await addViewer(page);
		await duplicate(probe);
		await probe.evaluate(async (element, wait) => {
			element.remove();
			if (wait) await new Promise((resolve) => setTimeout(resolve, wait));
			const host = document.createElement('div');
			document.body.append(host);
			host.append(element);
		}, pause);
		await expect(probe.locator('svg.paper')).toBeVisible();
		expect(await shapeCount(probe)).toBe(2);
		await probe.evaluate((element) => (element as VisioViewerElement).undo());
		expect(await shapeCount(probe)).toBe(1);
		await probe.evaluate((element) => (element as VisioViewerElement).redo());
		expect(await shapeCount(probe)).toBe(2);
		await removeViewer(probe);
		await expectCollected(page);
	});
