import { taskPane } from '../visio/ribbon';
import { expect, openHome, test } from './support/suite';

test('Visio keeps the canvas available when its inspector opens in a narrow host', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1440, height: 900 });
	await openHome(page);
	await page.locator('[data-create="vsdx"]').click();
	const viewer = page.locator('visio-viewer');
	const viewport = viewer.locator('.viewport');
	const workspace = viewer.locator('.workspace');
	const inspector = viewer.locator('.inspector-pane');
	await expect(viewer.locator('svg.paper')).toBeVisible();
	await expect(inspector).toBeHidden();
	const width = () => viewport.evaluate((node) => node.getBoundingClientRect().width);
	const undocked = await width();
	await taskPane(viewer, 'Shape Data');
	await expect(inspector).toBeVisible();
	await expect.poll(width).toBeLessThan(undocked - 200);

	// Resize only the editor: the surrounding desktop window remains 1440 CSS pixels wide.
	await viewer.evaluate((host) => {
		if (host instanceof HTMLElement) host.style.inlineSize = '560px';
	});
	await expect
		.poll(() => workspace.evaluate((node) => node.getBoundingClientRect().width))
		.toBe(560);
	await expect(inspector).toHaveCSS('position', 'absolute');
	const withInspector = await width();
	await inspector.getByRole('button', { name: 'Close Shape Data', exact: true }).click();
	await expect(inspector).toBeHidden();
	await expect.poll(width).toBe(withInspector);
});
