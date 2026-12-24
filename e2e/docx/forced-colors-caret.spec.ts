import { expect, test, type Page } from '@playwright/test';
import { newDocument } from './helpers';

/** The colours painted at the middle of the caret and beside it, on the empty page. */
async function paintedAtCaret(page: Page): Promise<{ caret: string; paper: string } | undefined> {
	const box = await page.locator('docx-editor .dve-print-caret').first().boundingBox();
	if (!box) return undefined;
	const clip = { x: box.x, y: box.y + box.height / 2, width: 24, height: 1 };
	const png = (await page.screenshot({ clip })).toString('base64');
	return page.evaluate(
		async ([data, width]) => {
			const blob = await (await fetch(`data:image/png;base64,${data}`)).blob();
			const bitmap = await createImageBitmap(blob);
			const context = new OffscreenCanvas(bitmap.width, 1).getContext('2d')!;
			context.drawImage(bitmap, 0, 0);
			const at = (x: number) => context.getImageData(Math.round(x), 0, 1, 1).data.join();
			return { caret: at(width / 2), paper: at(20) };
		},
		[png, box.width] as const,
	);
}

for (const colorScheme of ['light', 'dark'] as const) {
	test(`forced colours (${colorScheme} palette): the Print Layout caret stands out on the page`, async ({
		page,
	}) => {
		await page.emulateMedia({ forcedColors: 'active', colorScheme });
		await page.goto('/?framework=vanilla');
		await newDocument(page);
		const word = page.locator('docx-editor');
		await word.getByRole('tab', { name: 'View', exact: true }).click();
		await word.getByRole('button', { name: 'Print Layout', exact: true }).click();
		// Hold the caret still and wide enough to read a pixel of it.
		await word.evaluate((element) => {
			const style = document.createElement('style');
			style.textContent = '.dve-print-caret { animation: none !important; width: 6px !important; }';
			element.shadowRoot!.append(style);
		});
		await word.locator('.dve-print-page').first().click();
		await page.keyboard.type('Caret');
		await expect
			.poll(async () => {
				const paint = await paintedAtCaret(page);
				return paint !== undefined && paint.caret !== paint.paper;
			})
			.toBe(true);
	});
}
