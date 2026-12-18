/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * With several elements selected, an edit in the Format pane changes every selected element that
 * supports the field, as one undo step. The pane formats the primary element; the shared
 * `planFormatFanOut` carries the fields the edit changed to the rest of the selection, in all five
 * bindings. Only the changed fields travel, so an outline edit leaves each fill alone.
 *
 * Run: bunx playwright test format-pane-multi-selection
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { inspector, loadDeck, selectElement, elementWithText, settledBox } from './support/deck';
import { openFormatSection } from './support/format-pane';
import { chooseSelectValue, expectSelectValue } from './support/select-control';

test.use({ viewport: { width: 1440, height: 900 } });

interface StyleFacts {
	id: string;
	text: string;
	fillMode: string | undefined;
	strokeWidth: number | undefined;
}

/** The first two elements of slide 1 that carry a shape style and text, as the model holds them. */
function shapeFacts(page: Page): Promise<StyleFacts[]> {
	return page.evaluate(() => {
		const viewer = (window as unknown as { __pptxViewer: { getSlides(): unknown[] } }).__pptxViewer;
		const slide = viewer.getSlides()[0] as { elements: Record<string, any>[] };
		return slide.elements
			.filter((el) => el.shapeStyle && typeof el.text === 'string' && el.text.trim() !== '')
			.slice(0, 2)
			.map((el) => ({
				id: el.id as string,
				text: el.text as string,
				fillMode: el.shapeStyle.fillMode as string | undefined,
				strokeWidth: el.shapeStyle.strokeWidth as number | undefined,
			}));
	});
}

test('a fill and an outline edit reach both selected shapes and undo together', async ({
	page,
}) => {
	await loadDeck(page);
	const [first, second] = await shapeFacts(page);
	expect(first && second).toBeTruthy();
	const needle = (text: string): string => text.trim().split('\n')[0]!.slice(0, 20);

	await selectElement(page, elementWithText(page, needle(first!.text)));
	const target = elementWithText(page, needle(second!.text));
	const box = await settledBox(target, 'the second shape has no bounding box');
	await page.keyboard.down('Shift');
	await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
	await page.keyboard.up('Shift');
	await expect(inspector(page)).toBeVisible();

	const before = await shapeFacts(page);
	const fill = await openFormatSection(page, 'fill');
	const kind = fill.locator('[data-testid="fill-mode"]').first();
	await chooseSelectValue(page, kind, 'none');
	await expectSelectValue(kind, 'none');
	await expect
		.poll(async () => (await shapeFacts(page)).map((el) => el.fillMode))
		.toEqual(['none', 'none']);

	const outline = await openFormatSection(page, 'outline');
	const width = outline.locator('[data-testid="line-width"]').first();
	await width.fill('7');
	await width.press('Enter');
	await expect
		.poll(async () => (await shapeFacts(page)).map((el) => el.strokeWidth))
		.toEqual([7, 7]);

	// One undo takes back the outline of both shapes and leaves the fill change in place.
	await page.evaluate(() => (window as any).__pptxViewer.undo());
	await expect
		.poll(async () => (await shapeFacts(page)).map((el) => el.strokeWidth))
		.toEqual(before.map((el) => el.strokeWidth));
	expect((await shapeFacts(page)).map((el) => el.fillMode)).toEqual(['none', 'none']);
	await page.evaluate(() => (window as any).__pptxViewer.undo());
	await expect
		.poll(async () => (await shapeFacts(page)).map((el) => el.fillMode))
		.toEqual(before.map((el) => el.fillMode));
});
