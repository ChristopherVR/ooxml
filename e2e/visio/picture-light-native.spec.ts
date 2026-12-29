import { readFileSync } from 'node:fs';
import { expect, test, type Page } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { openDemo } from './demo-page';

const read = (type: string) =>
	readFileSync(
		new URL(`../../src/core/visio/__fixtures__/picture-light-native.${type}`, import.meta.url),
	);
const png = (bytes: Buffer) => `data:image/png;base64,${bytes.toString('base64')}`;

// Three swatches from each picture, including two rows with a bevel.
function swatches(page: Page, url: string) {
	return page.evaluate(async (url) => {
		const image = new Image();
		image.src = url;
		await image.decode();
		const { width, height } = image;
		const context = new OffscreenCanvas(width, height).getContext('2d')!;
		context.fillStyle = 'white';
		context.fillRect(0, 0, width, height);
		context.drawImage(image, 0, 0);
		const { data } = context.getImageData(0, 0, width, height);
		const at = (x: number, y: number) => {
			const index = 4 * (Math.round((y * height) / 10.5) * width + Math.round((x * width) / 10));
			// Keep a seam between triangles in perspective from deciding a whole swatch.
			return [0, 1, 2].map(
				(c) => [-1, 0, 1].map((dx) => data[index + 4 * dx + c]!).sort((a, b) => a - b)[1]!,
			);
		};
		const colours = Array.from({ length: 30 }, (_, i) => {
			const x = 1 + (i % 5) * 2;
			const y = 0.75 + Math.floor(i / 5) * 1.5;
			const face = [...at(x - 0.32, y - 0.2), ...at(x + 0.21, y - 0.2), ...at(x + 0.25, y + 0.2)];
			if (i < 20) return face;
			// The outer half of the bevel is offset when the picture is turned.
			const right = i >= 25 ? 0.535 : 0.68;
			// An opaque picture covers the inner half of the line. A clear corner shows it.
			const border =
				i === 20 || i === 23 ? [...at(x - 0.3, y - 0.524), ...at(x - 0.3, y - 0.475)] : [];
			return [
				...face,
				...at(x - 0.06, y - 0.44),
				...at(x + 0.22, y + 0.44),
				...at(x + right, y - 0.15),
				...border,
			];
		});
		const frames = Array.from({ length: 5 }, (_, i) => {
			const edges: number[] = [];
			const y = Math.round((9.75 * height) / 10.5);
			let dark = false;
			for (let x = Math.round((i * width) / 5); x < ((i + 1) * width) / 5; x++) {
				const line = data[4 * (y * width + x)]! < 180;
				if (line && !dark) edges.push((10 * x) / width);
				dark = line;
			}
			return edges;
		});
		return { colours, frames };
	}, url);
}

test('pictures take their 3-D light after colour adjustments on the page and in SVG', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1600, height: 1300 });
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	await page.locator('#file').setInputFiles({
		name: 'lights.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: read('vsdx'),
	});
	await expect(page.locator('#file-name')).toHaveText('lights.vsdx');
	const paper = viewer.locator('svg.paper');
	await expect(paper.locator('[data-converging] use').first()).toBeAttached();
	const native = await swatches(page, png(read('png')));
	const svg = await viewer.evaluate((node) => (node as VisioViewerElement).exportSvg().svg);
	for (const url of [
		png(await paper.screenshot()),
		`data:image/svg+xml,${encodeURIComponent(svg)}`,
	]) {
		const shown = await swatches(page, url);
		for (const [i, frame] of shown.frames.entries()) {
			expect(frame).toHaveLength(i < 2 ? 2 : 4);
			for (const [edge, x] of frame.entries())
				expect(Math.abs(x - native.frames[i]![edge]!)).toBeLessThan(0.025);
		}
		for (const [i, values] of shown.colours.entries()) {
			const off = values.map((v, c) => Math.abs(v - native.colours[i]![c]!));
			expect(Math.max(...off.slice(0, 9)), `face of picture ${i}`).toBeLessThanOrEqual(7);
			// A highlight on a slope can be further off than the broad, even face.
			const edge = off.slice(9);
			if (!edge.length) continue;
			expect(Math.max(...edge), `highlight on picture ${i}`).toBeLessThan(20);
			expect(
				edge.reduce((sum, d) => sum + d, 0) / edge.length,
				`bevel of picture ${i}`,
			).toBeLessThan(6);
		}
	}
	// These two pictures have Geometry1.NoShow set. The first is turned, the second is a wire frame.
	for (const row of [5, 6]) {
		const picture = paper.locator(`[data-shape-name="Picture 0 ${row}"]`);
		await picture.click();
		await expect(picture).toHaveAttribute('data-selected', 'true');
	}
});
