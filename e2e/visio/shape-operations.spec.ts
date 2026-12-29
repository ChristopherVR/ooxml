import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { openDemo } from './demo-page';

// Shapes drawn in Visio 16; its own results are in `operations-native.md`.
const drawing = new URL(
	'../../src/core/visio/__fixtures__/operations-native.vsdx',
	import.meta.url,
);

test('Developer > Operations makes new outlines and Behavior changes the shape', async ({
	page,
}, info) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.setViewportSize({ width: 1600, height: 1000 });
	await page.addInitScript(() =>
		localStorage.setItem('ooxml-visio-options', JSON.stringify({ 'tab-developer': true })),
	);
	await openDemo(page);
	await page.locator('#file').setInputFiles({
		name: 'operations.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: readFileSync(drawing),
	});
	const viewer = page.locator('visio-viewer');
	const shapes = () =>
		viewer.evaluate((element) => {
			const { document, pageIndex } = (element as VisioViewerElement).controller.state;
			return document!.pages[pageIndex]!.shapes.map((shape) => shape.id);
		});
	const selected = () =>
		viewer.evaluate((element) =>
			(element as VisioViewerElement).controller.state.selectedShapes.map((shape) => shape.id),
		);
	const before = await expect
		.poll(async () => (await shapes()).length)
		.toBe(2)
		.then(shapes);
	await viewer.evaluate((element) => {
		const { controller } = element as VisioViewerElement;
		const current = controller.state.document!.pages[controller.state.pageIndex]!;
		controller.selectShapes(
			current.shapes.map((shape) => ({ id: shape.id, name: shape.name, pageId: current.id })),
		);
	});
	await viewer.getByRole('tab', { name: 'Developer', exact: true }).click();
	const operations = viewer.locator('[data-menu="shape-operations"]');

	// With the keyboard: open the menu and choose its first command.
	await operations.locator('button').first().focus();
	await page.keyboard.press('Enter');
	await expect(viewer.getByRole('menuitem', { name: 'Union', exact: true })).toBeVisible();
	await page.screenshot({ path: info.outputPath('menu.png') });
	await viewer.getByRole('menuitem', { name: 'Union', exact: true }).press('Enter');
	await expect.poll(async () => (await shapes()).length).toBe(1);
	const [union] = await shapes();
	expect(before).not.toContain(union);
	expect(await selected()).toEqual([union]);
	await expect(viewer.locator(`[data-shape-id="${union}"] path`).first()).toBeVisible();
	// The keyboard is back on the drawing.
	await expect(viewer.locator('.viewport')).toBeFocused();
	await page.keyboard.press('Control+z');
	await expect.poll(shapes).toEqual(before);

	const choose = async (id: string) => {
		await viewer.evaluate((element, shape) => {
			const { controller } = element as VisioViewerElement;
			const current = controller.state.document!.pages[controller.state.pageIndex]!;
			controller.selectShapes([{ id: shape, name: shape, pageId: current.id }]);
		}, id);
	};
	await choose(before[0]!);
	await operations.locator('button').first().click();
	await viewer.getByRole('menuitem', { name: 'Offset...', exact: true }).click();
	const offset = viewer.locator('.shape-offset-dialog');
	await expect(offset.getByLabel('Distance (in)')).toBeFocused();
	await page.keyboard.type('0.1');
	await page.screenshot({ path: info.outputPath('offset.png') });
	await page.keyboard.press('Enter');
	await expect.poll(async () => (await shapes()).length).toBe(4);
	await expect(offset).not.toHaveAttribute('open', '');

	await choose(before[0]!);
	await viewer.locator('[command="shape-behavior"] button').click();
	const behavior = viewer.locator('.shape-behavior-dialog');
	const hidden = behavior.getByLabel('Non-printing shape');
	await expect(hidden).not.toBeChecked();
	await expect(behavior.getByLabel('Group selection')).toBeHidden();
	await hidden.check();
	await page.screenshot({ path: info.outputPath('behavior.png') });
	await behavior.locator('[label="OK"] button').click();
	await expect
		.poll(() =>
			viewer.evaluate((element, id) => {
				const { document, pageIndex } = (element as VisioViewerElement).controller.state;
				return document!.pages[pageIndex]!.shapes.find((shape) => shape.id === id)!.visibility
					?.nonPrinting;
			}, before[0]!),
		)
		.toBe(true);
	expect(errors).toEqual([]);
});
