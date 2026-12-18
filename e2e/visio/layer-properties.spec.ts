import { test, expect } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { openDemo } from './demo-page';
import { createVsdxFixture } from './fixture.mjs';
import { downloadCopy, ribbonGroup } from './ribbon';

async function layeredDrawing(): Promise<Buffer> {
	const zip = await JSZip.loadAsync(await createVsdxFixture('Review shape'));
	const pages = await zip.file('visio/pages/pages.xml')!.async('string');
	const layer =
		'<Section N="Layer"><Row IX="0"><Cell N="Name" V="Review"/><Cell N="Visible" V="1"/><Cell N="Print" V="1"/></Row></Section>';
	zip.file('visio/pages/pages.xml', pages.replace('</PageSheet>', layer + '</PageSheet>'));
	const drawing = await zip.file('visio/pages/page1.xml')!.async('string');
	zip.file(
		'visio/pages/page1.xml',
		drawing.replace('<Section N="Geometry"', '<Cell N="LayerMember" V="0"/><Section N="Geometry"'),
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`Layer Properties saves Print without saving a viewing-only hide (${framework})`, async ({
		page,
	}) => {
		await page.setViewportSize({ width: 1600, height: 1000 });
		await openDemo(
			page,
			framework === 'vanilla' ? '/demo/?sample=1' : `/demo-${framework}/?sample=1`,
		);
		const viewer = page.locator('visio-viewer');
		const upload = async (name: string, buffer: Buffer) => {
			await page
				.locator('#file')
				.setInputFiles({ name, mimeType: 'application/vnd.ms-visio.drawing', buffer });
			await expect(page.locator('#file-name')).toHaveText(name);
		};
		await upload('layers.vsdx', await layeredDrawing());
		const shape = viewer.locator('svg.paper [data-shape-id="1"]');
		await expect(shape).toBeVisible();
		const editMode = (readOnly: boolean) =>
			viewer.evaluate((node, value) => {
				if (!('readOnly' in node)) throw new Error('Visio viewer is not mounted');
				node.readOnly = value;
			}, readOnly);
		const open = async () => {
			await viewer.getByRole('tab', { name: 'Home', exact: true }).click();
			await ribbonGroup(viewer, 'Editing');
			await viewer.locator('[data-menu="layers"] button').first().click();
			await viewer.locator('[command="layer-properties"]').click();
		};
		const dialog = viewer.locator('.layer-properties-dialog');
		const visible = dialog.getByRole('checkbox', { name: 'Review: Visible' });
		const print = dialog.getByRole('checkbox', { name: 'Review: Print' });
		const ok = dialog.getByRole('button', { name: 'OK', exact: true });

		await editMode(true);
		await open();
		await expect(print).toBeDisabled();
		await visible.uncheck();
		await ok.click();
		await expect(shape).toBeHidden();
		await editMode(false);
		await open();
		await expect(visible).not.toBeChecked();
		await expect(print).toBeEnabled();
		await print.uncheck();
		await ok.click();
		await expect(dialog).toBeHidden();
		await expect(shape).toBeHidden();

		const button = await downloadCopy(viewer);
		const pending = page.waitForEvent('download');
		await button.click();
		const path = await (await pending).path();
		if (!path) throw new Error('Saved VSDX was not downloaded');
		await upload('reopened.vsdx', await readFile(path));
		await expect(shape).toBeVisible();
		await open();
		await expect(visible).toBeChecked();
		await expect(print).not.toBeChecked();
	});
}
