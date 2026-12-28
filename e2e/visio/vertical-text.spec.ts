import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { openDemo } from './demo-page';

const fixture = new URL(
	'../../src/core/visio/__fixtures__/vertical-text-native.vsdx',
	import.meta.url,
);

test('draws vertical text down its shape, finds it there, and edits it the same way', async ({
	page,
}) => {
	await openDemo(page);
	await page.locator('#file').setInputFiles({
		name: 'vertical.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: readFileSync(fixture),
	});
	await expect(page.locator('#file-name')).toHaveText('vertical.vsdx');
	const viewer = page.locator('visio-viewer');
	const text = viewer.locator('svg.paper text');
	await expect(text).toHaveText('Hxg abc');
	const shape = (await viewer.locator('svg.paper [data-shape-id]').first().boundingBox())!;
	const drawn = (await text.boundingBox())!;
	expect(drawn.height).toBeGreaterThan(2 * drawn.width);
	// From the top right corner of the shape, which is two inches wide.
	expect(Math.abs(drawn.y - shape.y)).toBeLessThan(3);
	expect(Math.abs(drawn.x + drawn.width - (shape.x + shape.width))).toBeLessThan(6);

	await page.mouse.dblclick(drawn.x + drawn.width / 2, drawn.y + drawn.height - 8);
	const editor = viewer.locator('#edit-text');
	await expect(editor).toBeVisible();
	await expect(editor).toHaveCSS('writing-mode', 'vertical-rl');
	const box = (await editor.boundingBox())!;
	expect(Math.abs(box.x + box.width - (shape.x + shape.width))).toBeLessThan(2);
	expect(Math.abs(box.y - shape.y)).toBeLessThan(2);
	await page.keyboard.press('End');
	await page.keyboard.type(' \u65e5\u672c');
	await page.keyboard.press('Escape');
	await expect(text).toHaveCount(2);
	// Upright ones have the forms of their font.
	await expect(text.last()).toHaveText('\u65e5\u672c');
	await expect(text.last()).toHaveCSS('font-feature-settings', '"vert"');
	const svg = await viewer.evaluate((element) => (element as VisioViewerElement).exportSvg().svg);
	expect(svg).toContain('matrix(0 1 -1 0 ');
	expect(svg).toContain('vert');
});
