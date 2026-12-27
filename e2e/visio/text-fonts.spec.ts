import { readFileSync } from 'node:fs';
import { expect, test } from '@playwright/test';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { openDemo } from './demo-page';

const fixture = new URL('../../src/core/visio/__fixtures__/text-fonts-native', import.meta.url);
const measured = JSON.parse(readFileSync(new URL(`${fixture.href}.json`), 'utf8')) as Record<
	string,
	{ parts: [text: string, size: number, baseline: number][] }
>;

// The fonts' numbers reach the page through the loading worker and a chunk of their own.
test('paints lines that mix fonts, and raised and lowered letters, where Visio does', async ({
	page,
}) => {
	await openDemo(page);
	await page.locator('#file').setInputFiles({
		name: 'fonts.vsdx',
		mimeType: 'application/vnd.ms-visio.drawing',
		buffer: readFileSync(new URL(`${fixture.href}.vsdx`)),
	});
	await expect(page.locator('#file-name')).toHaveText('fonts.vsdx');
	const viewer = page.locator('visio-viewer');
	for (const [index, [name, { parts }]] of Object.entries(measured).entries()) {
		await viewer.evaluate(
			(element, at) => (element as VisioViewerElement).controller.setPage(at),
			index,
		);
		const first = parts[0]![0];
		await expect(viewer.locator('svg.paper text')).toContainText(first);
		const painted = await viewer.locator('svg.paper text > tspan').evaluateAll((rows) =>
			rows.flatMap((row) => {
				let baseline = Number(row.getAttribute('y')) * 72;
				return [...row.children].map((span) => {
					baseline += Number(span.getAttribute('dy') ?? 0) * 72;
					return {
						text: span.textContent!.trim(),
						size: Number(span.getAttribute('font-size')) * 72,
						baseline,
					};
				});
			}),
		);
		for (const [text, size, baseline] of parts) {
			const near = painted.filter(
				(span) =>
					span.text.includes(text) &&
					Math.abs(span.size - size) < 0.1 &&
					Math.abs(span.baseline - baseline) < 0.1,
			);
			expect(near.length, `${name}: ${text} in ${JSON.stringify(painted)}`).toBeGreaterThan(0);
		}
	}
});
