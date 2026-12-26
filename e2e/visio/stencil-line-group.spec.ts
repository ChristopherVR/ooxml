import { expect, test, type Locator } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import {
	DOUBLE_LINE,
	lineDrawing,
	turnedLine,
} from '../../src/core/visio/stencil-line-test-fixtures';
import { openDemo } from './demo-page';
import { inventory } from './selection-resize-fixture';

/** Where the line is painted on the screen, relative to the first box. */
const painted = (viewer: Locator) =>
	viewer.evaluate((node) => {
		const root = node.shadowRoot!;
		const box = (id: string) =>
			root.querySelector(`svg.paper [data-shape-id="${id}"] [data-geometry]`)!;
		const line = box('3').getBoundingClientRect(),
			base = box('1').getBoundingClientRect();
		return [line.x - base.x, line.y - base.y, line.width, line.height].map(Math.round);
	});
const order = (viewer: Locator) =>
	viewer.evaluate((node) =>
		(node as VisioViewerElement).controller.state.document!.pages[0]!.shapes.map(({ id }) => id),
	);

test('a double line of a stencil is grouped, moved, saved, reopened and ungrouped', async ({
	page,
}) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.setViewportSize({ width: 1600, height: 1000 });
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	const open = async (name: string, bytes: Uint8Array) => {
		await page.locator('#file').setInputFiles({
			name,
			mimeType: 'application/vnd.ms-visio.drawing',
			buffer: Buffer.from(bytes),
		});
		await expect(page.locator('#file-name')).toHaveText(name);
		await inventory(viewer);
	};
	await open(
		'lines.vsdx',
		await lineDrawing({ master: DOUBLE_LINE, connector: turnedLine(0.05, -0.05) }),
	);
	const before = await painted(viewer);
	const viewport = viewer.locator('.viewport');
	await viewport.press('Control+a');
	await viewport.press('Control+Shift+g');
	await expect.poll(() => order(viewer)).toEqual(['4']);
	expect((await inventory(viewer)).error).toBe('');
	expect(await painted(viewer)).toEqual(before);
	await viewer.locator('.qat [data-command="undo"]').click();
	await expect.poll(() => order(viewer)).toEqual(['1', '2', '3']);
	expect(await painted(viewer)).toEqual(before);
	await viewer.locator('.qat [data-command="redo"]').click();
	await expect.poll(() => order(viewer)).toEqual(['4']);

	const group = viewer.locator('svg.paper [data-shape-id="4"]');
	await group.focus();
	await group.press('Enter');
	await expect(viewer.locator('[data-resize-handle]')).toHaveCount(8);
	const start = (await inventory(viewer)).shapes[0]!.pin!.pinX;
	await viewport.press('ArrowRight');
	await expect.poll(async () => (await inventory(viewer)).shapes[0]!.pin!.pinX).not.toBe(start);
	expect(await painted(viewer)).toEqual(before);

	await open('saved.vsdx', new Uint8Array((await inventory(viewer)).bytes));
	expect(await order(viewer)).toEqual(['4']);
	expect(await painted(viewer)).toEqual(before);
	await viewport.press('Control+a');
	await viewport.press('Control+Shift+u');
	await expect.poll(() => order(viewer)).toEqual(['1', '2', '3']);
	expect((await inventory(viewer)).error).toBe('');
	expect(await painted(viewer)).toEqual(before);
	expect(errors).toEqual([]);
});
