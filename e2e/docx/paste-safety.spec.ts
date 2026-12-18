import { expect, test } from '@playwright/test';
import { newDocument } from './helpers';

test('run properties pasted from a page cannot load an address', async ({ page }) => {
	const requests: string[] = [];
	await page.route('https://evil.test/**', (route) => {
		requests.push(route.request().url());
		return route.abort();
	});
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const surface = page.locator('docx-editor .ProseMirror').first();
	await surface.click();
	const hostile = '0;background:url(https://evil.test/x);';
	const html = [
		{ textBorder: { style: 'single', spacePoints: hostile } },
		{ fontSize: `1pt;background:url(https://evil.test/size);` },
		{ textGlow: { rad: 9525, color: { srgb: 'red;background:url(https://evil.test/glow)' } } },
		{ textFill: { color: { srgb: 'red;background:url(https://evil.test/fill)' } } },
	]
		.map((props, at) => {
			const span = `<span data-run-props='${JSON.stringify(props)}'>Pasted ${at} </span>`;
			return `${span}<br data-run-properties='${JSON.stringify(props)}'>`;
		})
		.join('');
	await surface.evaluate((element, data) => {
		const clipboardData = new DataTransfer();
		clipboardData.setData('text/html', `<p>${data}</p>`);
		element.dispatchEvent(
			new ClipboardEvent('paste', { clipboardData, bubbles: true, cancelable: true }),
		);
	}, html);
	await expect(surface).toContainText('Pasted 3');
	await page.waitForLoadState('networkidle');
	expect(await surface.innerHTML()).not.toContain('evil.test');
	expect(requests).toEqual([]);
});
