import { test, expect, type Locator } from '@playwright/test';
import { openDemo } from './demo-page';

/** Sets `customization.capabilities.copy`, the object every binding forwards as one prop. */
const setCopy = (viewer: Locator, copy: boolean) =>
	viewer.evaluate((node, allowed) => {
		(node as HTMLElement & { customization: unknown }).customization = allowed
			? null
			: { capabilities: { copy: false } };
	}, copy);

/**
 * Starts a drag of selected text from `target` inside the viewer, as the browser does for a text
 * selection, a link or a picture; returns whether the drag may start and what it would carry.
 */
const dragText = (target: Locator, extra?: Record<string, string>) =>
	target.evaluate((node, more) => {
		const data = new DataTransfer();
		data.setData('text/plain', 'Process step');
		for (const [type, value] of Object.entries(more ?? {})) data.setData(type, value);
		const started = node.dispatchEvent(
			new DragEvent('dragstart', {
				dataTransfer: data,
				bubbles: true,
				composed: true,
				cancelable: true,
			}),
		);
		return { started, types: [...data.types] };
	}, extra);

test.describe('customization.capabilities.copy: false', () => {
	test('stencil masters still drag onto the page while text drags out are refused', async ({
		page,
	}) => {
		await page.setViewportSize({ width: 1440, height: 1000 });
		await openDemo(page);
		const viewer = page.locator('visio-viewer');
		const status = viewer.locator('[data-status]');

		// Control: with copy on, a text drag starts and carries its text.
		expect(await dragText(status)).toEqual({ started: true, types: ['text/plain'] });

		await setCopy(viewer, false);
		expect((await dragText(status)).started).toBe(false);
		// The viewer's own drags keep their ids and lose the text the browser added.
		const own = await dragText(status, { 'application/x-visio-viewer-master': 'rectangle' });
		expect(own).toEqual({ started: true, types: ['application/x-visio-viewer-master'] });

		// A real drag from the Shapes window still drops a shape.
		const shapes = viewer.locator('svg.paper > g > [data-shape-id]');
		const before = await shapes.count();
		await viewer
			.locator('#shapes-stencils')
			.getByRole('button', { name: 'Process', exact: true })
			.dragTo(viewer.locator('svg.paper'), { targetPosition: { x: 160, y: 160 } });
		await expect(shapes).toHaveCount(before + 1);
		await expect(status).toHaveText(/added from Basic Flowchart Shapes/);
	});
});
