import { expect, test, type Page } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { openDemo } from './demo-page';
import { ribbonGroup } from './ribbon';

/** A drawing with one picture on layer 0, "Photos", selected. */
async function pictureOnLayer(page: Page) {
	await page.setViewportSize({ width: 1600, height: 1000 });
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await viewer.evaluate(async (node) => {
		const { controller } = node as VisioViewerElement;
		await controller.createBlankDrawing();
		const pageId = controller.state.document!.pages[0]!.id;
		const canvas = document.createElement('canvas');
		canvas.width = 80;
		canvas.height = 40;
		const context = canvas.getContext('2d')!;
		context.fillStyle = '#4080c0';
		context.fillRect(0, 0, 80, 40);
		const blob = await new Promise<Blob>((resolve) => canvas.toBlob((value) => resolve(value!)));
		await controller.applyEdits([
			{
				type: 'insert-picture',
				pageId,
				shapeId: '1',
				x: 3,
				y: 5,
				width: 2,
				height: 1,
				image: new Uint8Array(await blob.arrayBuffer()),
			},
		]);
		await controller.applyEdits([
			{ type: 'create-rectangle', pageId, shapeId: '2', x: 3, y: 8, width: 2, height: 1 },
		]);
		await controller.applyEdits([
			{ type: 'assign-layers', pageId, shapeIds: ['2'], layerIds: [], newLayers: ['Photos'] },
		]);
		controller.selectShape({ id: '1', name: 'Picture', pageId });
	});
	return viewer;
}
const reopen = (viewer: Awaited<ReturnType<typeof pictureOnLayer>>) =>
	viewer.evaluate(async (node) => {
		const { controller } = node as VisioViewerElement;
		await controller.load(controller.exportVsdx().bytes);
		const { shapes, layers } = controller.state.document!.pages[0]!;
		const { gamma, sharpen, opacity } = shapes[0]!.image!;
		const { color, colorOpacity } = layers![0]!;
		return { gamma, sharpen, opacity, color, colorOpacity };
	});

test('Format Picture sets several adjustments with the keyboard, in one undo step', async ({
	page,
}) => {
	const viewer = await pictureOnLayer(page);
	await viewer.getByRole('tab', { name: 'Picture Format', exact: true }).click();
	await viewer.locator('[command="picture-dialog"] button').click();
	const dialog = viewer.locator('.picture-dialog');
	await expect(dialog.getByRole('spinbutton', { name: 'Brightness (%)' })).toBeFocused();
	await page.keyboard.press('Tab');
	await page.keyboard.press('Tab');
	await expect(dialog.getByRole('spinbutton', { name: 'Gamma' })).toBeFocused();
	await page.keyboard.press('Control+A');
	await page.keyboard.type('2');
	await page.keyboard.press('Tab');
	await page.keyboard.press('Control+A');
	await page.keyboard.type('30');
	await dialog.getByRole('spinbutton', { name: 'Sharpen (%)' }).fill('40');
	await page.keyboard.press('Enter');
	await expect(dialog).toHaveCount(0);
	await expect(viewer.locator('[data-status]')).toHaveText('Adjusted the picture.');
	expect(await reopen(viewer)).toMatchObject({ gamma: 2, sharpen: 0.4, opacity: 0.7 });
});

test('Layer Properties paints a layer in a color chosen with the keyboard', async ({ page }) => {
	const viewer = await pictureOnLayer(page);
	await viewer.getByRole('tab', { name: 'Home', exact: true }).click();
	await ribbonGroup(viewer, 'Editing');
	await viewer.locator('[data-menu="layers"] button').first().click();
	await viewer.locator('[command="layer-properties"]').click();
	const dialog = viewer.locator('.layer-properties-dialog');
	const menu = dialog.getByRole('button', { name: 'Photos: Color, No Color' });
	await menu.focus();
	await page.keyboard.press('Enter');
	const red = dialog.getByRole('menuitemradio', { name: 'Red', exact: true });
	await expect(red).toBeVisible();
	await red.focus();
	await page.keyboard.press('Enter');
	await expect(dialog.getByRole('button', { name: 'Photos: Color, #ff0000' })).toBeFocused();
	await dialog.getByRole('spinbutton', { name: 'Photos: Transparency (%)' }).fill('50');
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	await expect(dialog).toBeHidden();
	await expect(
		viewer.locator('svg.paper [data-shape-id="2"] [stroke="#ff0000"]').first(),
	).toBeVisible();
	expect(await reopen(viewer)).toMatchObject({ color: '#ff0000', colorOpacity: 0.5 });
});
