/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * A whole paragraph dragged to another place inside the box being edited, in every binding.
 *
 * Dropped at the end of a paragraph the browser adds a block without the editor's token, which
 * used to leave the list editor unreadable: paragraph formats stopped being drawn until the edit
 * ended.
 *
 * Run: bunx playwright test inline-paragraph-drag
 */
import { expect, test } from '@playwright/test';
import type { Locator, Page } from '@playwright/test';

import { elementWithText, fixture, loadDeck, selectElement } from './support/deck';

interface ViewerWindow {
	__pptxViewer: {
		getSlides(): {
			elements: {
				id: string;
				text?: string;
				textStyle?: object;
				textSegments?: { text: string; style?: object; paragraphLevel?: number }[];
			}[];
		}[];
		updateElement(id: string, patch: Record<string, unknown>): void;
	};
}

const bulletedParagraphs = (page: Page) =>
	page.evaluate(() => {
		const viewer = (window as unknown as ViewerWindow).__pptxViewer;
		const source = viewer.getSlides()[0]!.elements.find((el) => el.text?.includes('SOURCE'))!;
		const style = { ...source.textSegments?.[0]?.style, fontSize: 18 };
		const paragraph = (text: string, char: string, paragraphLevel: number) => ({
			text,
			style,
			bulletInfo: { char },
			paragraphLevel,
		});
		const end = { text: '\n', style: {}, isParagraphBreak: true };
		viewer.updateElement(source.id, {
			height: 200,
			width: 300,
			text: 'First\nSecond\nThird',
			textSegments: [
				paragraph('First', '-', 0),
				end,
				paragraph('Second', '*', 1),
				end,
				paragraph('Third', '+', 0),
			],
		});
		return source.id;
	});

/** The middle of the first line of `block`, or the end of its last one. */
const textPoint = (block: Locator, where: 'middle' | 'end') =>
	block.evaluate((element, at) => {
		const range = document.createRange();
		range.selectNodeContents(element);
		const lines = range.getClientRects();
		const line = lines[at === 'end' ? lines.length - 1 : 0]!;
		return {
			x: at === 'end' ? line.right - 1 : line.x + line.width / 2,
			y: line.y + line.height / 2,
		};
	}, where);

test('a paragraph dragged to the end of another keeps the list drawn', async ({ page }) => {
	await loadDeck(page, fixture('format-painter.pptx'));
	const id = await bulletedParagraphs(page);
	const target = elementWithText(page, 'Second');
	await selectElement(page, target);
	await target.dblclick();
	const editor = page.locator('[data-inline-editor]');
	await expect(editor).toBeVisible();
	const blocks = editor.locator('[data-pptx-list-paragraph]');
	await expect(blocks).toHaveCount(3);
	// The first paragraph with its paragraph end.
	await blocks.first().evaluate((element) => {
		const range = document.createRange();
		range.setStart(element, 0);
		range.setEnd(element.nextElementSibling!, 0);
		window.getSelection()!.removeAllRanges();
		window.getSelection()!.addRange(range);
	});
	const from = await textPoint(blocks.first(), 'middle');
	const to = await textPoint(blocks.last(), 'end');
	await page.mouse.move(from.x, from.y);
	await page.mouse.down();
	await page.mouse.move(from.x + 8, from.y + 8, { steps: 4 });
	await page.mouse.move(to.x, to.y, { steps: 8 });
	await page.mouse.up();

	await expect(editor).toContainText('ThirdFirst');
	// Every block is one the list editor knows, the one the browser added included.
	const all = blocks.first().locator('xpath=..').locator(':scope > *');
	await expect.poll(async () => (await all.count()) - (await blocks.count())).toBe(0);
	// And it still draws paragraph formats: the level of the first is its indent.
	const lefts = () =>
		blocks.evaluateAll((elements) =>
			elements.slice(0, 2).map((element) => element.getBoundingClientRect().left),
		);
	await expect.poll(async () => (await lefts())[0]! > (await lefts())[1]!).toBe(true);

	await page.keyboard.press('ControlOrMeta+Enter');
	await expect(editor).toBeHidden();
	await expect
		.poll(() =>
			page.evaluate((elementId) => {
				const viewer = (window as unknown as ViewerWindow).__pptxViewer;
				const element = viewer.getSlides()[0]!.elements.find((el) => el.id === elementId)!;
				return (element.textSegments ?? [])
					.filter((segment) => segment.text.trim())
					.map((segment) => [segment.text, segment.paragraphLevel]);
			}, id),
		)
		.toEqual([
			['Second', 1],
			['Third', 0],
			['First', undefined],
		]);
});
