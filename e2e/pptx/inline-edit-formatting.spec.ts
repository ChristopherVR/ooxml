/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * Formatting while text is being typed, in every binding.
 *
 * The inline editors hand the model their text only when the edit ends, so a command built from
 * the model used to write the text from before the edit and lose what was typed. Formatting also
 * has to reach only the selected characters. Both are the shared `liveTextFormatPatch`
 * (`render/live-text-format.ts`); React has its own path to the same result.
 *
 * Run: bunx playwright test inline-edit-formatting
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { elementWithText, fixture, loadDeck, selectElement } from './support/deck';

// Home groups collapse into popups below about 1900px; this spec drives the expanded controls.
test.use({ viewport: { width: 1920, height: 1000 } });

interface RunStyle {
	bold?: boolean;
	italic?: boolean;
	fontSize?: number;
	align?: string;
}

interface ModelElement {
	id: string;
	text?: string;
	textStyle?: RunStyle;
	textSegments?: { text: string; style?: RunStyle }[];
}

/** The viewer handle every demo puts on `window`. */
interface ViewerWindow {
	__pptxViewer: {
		getSlides(): { elements: ModelElement[] }[];
		updateElement(id: string, patch: Record<string, unknown>): void;
	};
}

const editor = (page: Page) => page.locator('[data-inline-editor]');

/** Open the box "SOURCE" for typing, as a bulleted list when asked, and type ` typed` at its end. */
async function typeIntoBox(page: Page, list: boolean): Promise<string> {
	await loadDeck(page, fixture('format-painter.pptx'));
	const id = await page.evaluate((bulleted) => {
		const viewer = (window as unknown as ViewerWindow).__pptxViewer;
		const source = viewer.getSlides()[0]!.elements.find((el) => el.text?.includes('SOURCE'))!;
		const style = { ...source.textSegments?.[0]?.style, bold: false, italic: false };
		viewer.updateElement(source.id, {
			text: 'Item',
			textStyle: { ...source.textStyle, bold: false, italic: false },
			textSegments: [{ text: 'Item', style, ...(bulleted ? { bulletInfo: { char: '•' } } : {}) }],
		});
		return source.id;
	}, list);
	const target = elementWithText(page, 'Item');
	await selectElement(page, target);
	await target.dblclick();
	await expect(editor(page)).toBeVisible();
	await page.keyboard.press('ControlOrMeta+End');
	await page.keyboard.type(' typed');
	await expect(editor(page)).toContainText('Item typed');
	return id;
}

async function selectLast(page: Page, count: number): Promise<void> {
	for (let index = 0; index < count; index++) {
		await page.keyboard.press('Shift+ArrowLeft');
	}
}

const leave = (page: Page) => page.keyboard.press('ControlOrMeta+Enter');

/** The text runs of element `id` in the model with the given style member, adjacent equals joined. */
function runs(page: Page, id: string, key: keyof RunStyle): Promise<[string, unknown][]> {
	return page.evaluate(
		([elementId, member]) => {
			const viewer = (window as unknown as ViewerWindow).__pptxViewer;
			const element = viewer.getSlides()[0]!.elements.find((el) => el.id === elementId)!;
			const out: [string, unknown][] = [];
			for (const { text, style } of element.textSegments ?? []) {
				const value = style?.[member as 'bold'] ?? element.textStyle?.[member as 'bold'] ?? false;
				const last = out.at(-1);
				if (last && last[1] === value) {
					last[0] += text;
				} else if (text.replace(/^•\s*/u, '') !== '') {
					out.push([text, value]);
				}
			}
			return out;
		},
		[id, key] as const,
	);
}

for (const list of [true, false]) {
	test.describe(list ? 'in a bulleted text box' : 'in a plain text box', () => {
		test('Ctrl+B keeps the typed text and makes it bold', async ({ page }) => {
			const id = await typeIntoBox(page, list);
			await page.keyboard.press('ControlOrMeta+b');
			await expect(editor(page)).toContainText('Item typed');
			await leave(page);
			await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item typed', true]]);
		});

		test('typing goes on after a format, and the next format keeps it too', async ({ page }) => {
			const id = await typeIntoBox(page, list);
			await page.keyboard.press('ControlOrMeta+i');
			await page.keyboard.type(' more');
			await page.keyboard.press('ControlOrMeta+b');
			await leave(page);
			await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item typed more', true]]);
			expect(await runs(page, id, 'italic')).toEqual([['Item typed more', true]]);
		});

		test('Ctrl+B formats only the selected characters, and again takes it back', async ({
			page,
		}) => {
			const id = await typeIntoBox(page, list);
			await selectLast(page, 5);
			await page.keyboard.press('ControlOrMeta+b');
			await expect
				.poll(() => runs(page, id, 'bold'))
				.toEqual([
					['Item ', false],
					['typed', true],
				]);
			await page.keyboard.press('ControlOrMeta+b');
			await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item typed', false]]);
			await page.keyboard.press('ControlOrMeta+b');
			await leave(page);
			await expect(editor(page)).toBeHidden();
			await expect
				.poll(() => runs(page, id, 'bold'))
				.toEqual([
					['Item ', false],
					['typed', true],
				]);
		});

		test('the Home tab formats the selected part of the typed text', async ({ page }) => {
			const id = await typeIntoBox(page, list);
			await selectLast(page, 5);
			await page.getByRole('button', { name: 'Bold', exact: true }).first().click();
			await expect
				.poll(() => runs(page, id, 'bold'))
				.toEqual([
					['Item ', false],
					['typed', true],
				]);
		});

		test('the Home tab centres the typed paragraph', async ({ page }) => {
			const id = await typeIntoBox(page, list);
			await page.getByRole('button', { name: 'Align center', exact: true }).first().click();
			await expect.poll(() => runs(page, id, 'align')).toEqual([['Item typed', 'center']]);
		});
	});
}
