import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { createVsdxFixture } from './fixture.mjs';
import { openDemo } from './demo-page';

const part = 'visio/pages/page1.xml';
const label = 'Hidden ShapeSheet label';

test('HideText suppresses drawing text without losing it in the VSDX', async ({ page }) => {
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	const candidate = viewer.locator('svg.paper [data-shape-id="1"]');
	const zip = await JSZip.loadAsync(await createVsdxFixture(label));
	const xml = await zip.file(part)!.async('string');
	for (const hidden of [1, 0]) {
		const name = `label-${hidden}.vsdx`;
		zip.file(part, xml.replace('<Text>', `<Cell N="HideText" V="${hidden}"/><Text>`));
		await page.locator('#file').setInputFiles({
			name,
			mimeType: 'application/vnd.ms-visio.drawing',
			buffer: await zip.generateAsync({ type: 'nodebuffer' }),
		});
		await expect(page.locator('#file-name')).toHaveText(name);
		await expect(candidate.locator('path').first()).toBeVisible();
		await expect(candidate.locator('text')).toHaveCount(hidden ? 0 : 1);
		if (hidden) {
			await candidate.dblclick();
			const editor = viewer.locator('#edit-text');
			await expect(editor).toHaveValue(label);
			await editor.press('Escape');
			await expect(editor).toHaveCount(0);
			await expect(candidate.locator('text')).toHaveCount(0);
		}
		const retained = await viewer.evaluate((element) => {
			const { controller } = element as VisioViewerElement;
			return {
				label: controller.state.document!.pages[0]!.shapes[0]!.text.plainText,
				bytes: [...controller.exportVsdx().bytes],
			};
		});
		expect(retained.label).toBe(label);
		const saved = await JSZip.loadAsync(Uint8Array.from(retained.bytes));
		expect(await saved.file(part)!.async('string')).toContain(`<Text>${label}</Text>`);
	}
});
