import { expect, test, type Locator } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { openDemo } from './demo-page';

const pictureState = (viewer: Locator) =>
	viewer.evaluate((node) => {
		const { controller } = node as VisioViewerElement;
		const image = controller.state.document!.pages[0]!.shapes[0]!.image!;
		return { width: image.pixelWidth, height: image.pixelHeight, contrast: image.contrast ?? 0.5 };
	});

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: Auto Balance and Compression each undo and survive reopening`, async ({
		page,
	}) => {
		const errors: string[] = [];
		page.on('pageerror', (error) => errors.push(error.message));
		await page.setViewportSize({ width: 1600, height: 1000 });
		await openDemo(
			page,
			framework === 'vanilla' ? '/demo/?sample=1' : `/demo-${framework}/?sample=1`,
		);
		const viewer = page.locator('visio-viewer');
		await viewer.evaluate(async (node) => {
			const { controller } = node as VisioViewerElement;
			await controller.createBlankDrawing();
			const pageId = controller.state.document!.pages[0]!.id;
			const canvas = document.createElement('canvas');
			canvas.width = 384;
			canvas.height = 192;
			const context = canvas.getContext('2d')!;
			const data = context.createImageData(384, 192);
			for (let i = 0; i < data.data.length; i++)
				data.data[i] = i % 4 === 3 ? 255 : 32 + ((i * 7919 + (i >> 4)) % 96);
			context.putImageData(data, 0, 0);
			const blob = await new Promise<Blob>((resolve) => canvas.toBlob((value) => resolve(value!)));
			await controller.applyEdits([
				{
					type: 'insert-picture',
					pageId,
					shapeId: '1',
					x: 3,
					y: 3,
					width: 2,
					height: 1,
					image: new Uint8Array(await blob.arrayBuffer()),
				},
			]);
			controller.selectShape({ id: '1', name: 'Picture', pageId });
		});
		await viewer.getByRole('tab', { name: 'Picture Format', exact: true }).click();
		const panel = viewer.locator('[data-ribbon-tab="picture-format"]');
		await panel.locator('[command="picture-auto-balance"] button').click();
		const status = viewer.locator('[data-status]');
		await expect(status).toHaveText('Adjusted the picture.');
		await expect(viewer.locator('svg.paper image')).toHaveAttribute('filter', /visio-image-adjust/);
		const menu = panel.locator('[data-menu="picture-compression"]');
		await menu.getByRole('button', { name: 'Compression', exact: true }).click();
		await menu.getByText('Email (96 ppi)', { exact: true }).click();
		await expect(status).toHaveText('Compressed the picture.');
		const compressed = { width: 192, height: 96, contrast: 0.75 };
		expect(await pictureState(viewer)).toEqual(compressed);
		await viewer.evaluate((node) => (node as VisioViewerElement).controller.undo());
		expect(await pictureState(viewer)).toEqual({ width: 384, height: 192, contrast: 0.75 });
		await viewer.evaluate((node) => (node as VisioViewerElement).controller.undo());
		expect(await pictureState(viewer)).toEqual({ width: 384, height: 192, contrast: 0.5 });
		await viewer.evaluate(async (node) => {
			const { controller } = node as VisioViewerElement;
			await controller.redo();
			await controller.redo();
			await controller.load(controller.exportVsdx().bytes);
		});
		expect(await pictureState(viewer)).toEqual(compressed);
		expect(errors).toEqual([]);
	});
}
