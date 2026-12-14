import { taskPane } from '../visio/ribbon';
import { expect, openHome, test } from './support/suite';

test('closing Visio Pan & Zoom by keyboard restores focus to the diagram', async ({ page }) => {
	await page.setViewportSize({ width: 1440, height: 900 });
	await openHome(page);
	await page.locator('[data-create="vsdx"]').click();
	const viewer = page.locator('visio-viewer');
	const canvas = viewer.getByRole('region', { name: 'Diagram canvas', exact: true });
	const pane = viewer.getByRole('region', { name: 'Pan & Zoom', exact: true });
	const close = pane.getByRole('button', { name: 'Close Pan & Zoom', exact: true });
	await expect(viewer.locator('svg.paper')).toBeVisible();
	await taskPane(viewer, 'Pan & Zoom');
	await expect(pane).toBeVisible();
	await close.focus();
	await expect(close).toBeFocused();
	await page.keyboard.press('Enter');
	await expect(pane).toBeHidden();
	await expect(canvas).toBeFocused();

	await taskPane(viewer, 'Pan & Zoom');
	await expect(pane).toBeVisible();
	const elsewhere = viewer.getByRole('tab', { name: 'View', exact: true });
	await elsewhere.focus();
	await expect(elsewhere).toBeFocused();
	await close.evaluate((button) => {
		if (button instanceof HTMLButtonElement) button.click();
	});
	await expect(pane).toBeHidden();
	await expect(elsewhere).toBeFocused();

	await taskPane(viewer, 'Pan & Zoom');
	await expect(pane).toBeVisible();
	await close.click();
	await expect(pane).toBeHidden();
	await expect(canvas).not.toBeFocused();
});
