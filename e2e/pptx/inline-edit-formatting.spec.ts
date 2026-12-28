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
import type { Locator, Page } from '@playwright/test';

import { elementWithText, fixture, inspector, loadDeck, selectElement } from './support/deck';
import { openFormatSection, settleColor } from './support/format-pane';
import { pressShortcut } from './support/keyboard';

// Home groups collapse into popups below about 1900px; this spec drives the expanded controls.
test.use({ viewport: { width: 1920, height: 1000 } });

interface RunStyle {
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	fontSize?: number;
	color?: string;
	align?: string;
}

interface ModelElement {
	id: string;
	text?: string;
	textStyle?: RunStyle;
	textSegments?: {
		text: string;
		style?: RunStyle;
		isParagraphBreak?: boolean;
		paragraphProperties?: { align?: string; paragraphMarginLeft?: number };
	}[];
}

/** The viewer handle every demo puts on `window`. */
interface ViewerWindow {
	__pptxViewer: {
		getSlides(): { elements: ModelElement[] }[];
		updateElement(id: string, patch: Record<string, unknown>): void;
		undo(): void;
		getSelectedElementIds(): string[];
	};
}

const editor = (page: Page) => page.locator('[data-inline-editor]');

/** Open the box "SOURCE" for typing, as a bulleted list when asked, and type ` typed` at its end. */
async function typeIntoBox(
	page: Page,
	list: boolean,
	segments?: Record<string, unknown>[],
): Promise<string> {
	await loadDeck(page, fixture('format-painter.pptx'));
	const id = await page.evaluate(
		([bulleted, own]) => {
			const viewer = (window as unknown as ViewerWindow).__pptxViewer;
			const source = viewer.getSlides()[0]!.elements.find((el) => el.text?.includes('SOURCE'))!;
			const style = { ...source.textSegments?.[0]?.style, bold: false, italic: false };
			viewer.updateElement(source.id, {
				text: own?.map((segment) => segment.text).join('') ?? 'Item',
				textStyle: { ...source.textStyle, bold: false, italic: false },
				textSegments: own?.map((segment) => ({ ...segment, style })) ?? [
					{ text: 'Item', style, ...(bulleted ? { bulletInfo: { char: '•' } } : {}) },
				],
			});
			return source.id;
		},
		[list, segments] as const,
	);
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

async function backspace(page: Page, count: number): Promise<void> {
	for (let index = 0; index < count; index++) {
		await page.keyboard.press('Backspace');
	}
}

/**
 * Open the pane's Font section, then go on typing in the box showing `text`. Clicking the section's
 * heading ends an edit, so it is opened before this one starts: the pane is used during the edit.
 */
async function openFontThenType(page: Page, text: string, more: string): Promise<Locator> {
	await expect(inspector(page)).toBeVisible();
	await leave(page);
	await expect(editor(page)).toBeHidden();
	const font = await openFormatSection(page, 'font');
	await elementWithText(page, text).dblclick();
	await expect(editor(page)).toBeFocused();
	await page.keyboard.press('ControlOrMeta+End');
	await page.keyboard.type(more);
	await expect(editor(page)).toContainText(text + more);
	return font.locator('input[type="color"]').first();
}

const undo = (page: Page) =>
	page.evaluate(() => (window as unknown as ViewerWindow).__pptxViewer.undo());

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

/** The paragraphs of element `id` with the alignment and the left margin each has of its own. */
function paragraphs(page: Page, id: string) {
	return page.evaluate((elementId) => {
		const viewer = (window as unknown as ViewerWindow).__pptxViewer;
		const element = viewer.getSlides()[0]!.elements.find((el) => el.id === elementId)!;
		const out: { text: string; align?: string; marginLeft?: number }[] = [];
		let opens = true;
		for (const { text, isParagraphBreak, paragraphProperties } of element.textSegments ?? []) {
			if (isParagraphBreak || text === '\n') {
				opens = true;
			} else if (opens) {
				const { align, paragraphMarginLeft: marginLeft } = paragraphProperties ?? {};
				out.push({ text, align, marginLeft });
				opens = false;
			} else {
				out.at(-1)!.text += text;
			}
		}
		return out;
	}, id);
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

		test('Ctrl+U underlines the selected characters', async ({ page }) => {
			const id = await typeIntoBox(page, list);
			await selectLast(page, 5);
			await page.keyboard.press('ControlOrMeta+u');
			await leave(page);
			await expect
				.poll(() => runs(page, id, 'underline'))
				.toEqual([
					['Item ', false],
					['typed', true],
				]);
		});

		test('Clear Formatting clears the selected characters and keeps the rest', async ({ page }) => {
			const id = await typeIntoBox(page, list);
			await page.keyboard.press('ControlOrMeta+b');
			await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item typed', true]]);
			await selectLast(page, 5);
			await page.getByRole('button', { name: 'Clear Formatting', exact: true }).first().click();
			await expect
				.poll(() => runs(page, id, 'bold'))
				.toEqual([
					['Item ', true],
					['typed', false],
				]);
		});

		test('a larger font size reaches only the selected characters', async ({ page }) => {
			const id = await typeIntoBox(page, list);
			const [[, size]] = (await runs(page, id, 'fontSize')) as [[string, number]];
			await selectLast(page, 5);
			await page.keyboard.press('ControlOrMeta+Shift+>');
			await leave(page);
			await expect
				.poll(async () => (await runs(page, id, 'fontSize')).map(([text]) => text))
				.toEqual(['Item ', 'typed']);
			const [first, second] = await runs(page, id, 'fontSize');
			expect(first![1]).toBe(size);
			expect(second![1]).toBeGreaterThan(size);
		});

		test('a Format pane edit keeps the typed text', async ({ page }) => {
			const id = await typeIntoBox(page, list);
			const color = await openFontThenType(page, 'Item typed', ' more');
			await settleColor(color, '#ff00ff');
			await expect(editor(page)).toContainText('Item typed more');
			await expect.poll(() => runs(page, id, 'color')).toEqual([['Item typed more', '#ff00ff']]);
		});

		test('the Format pane changes the words that were selected, one change after another', async ({
			page,
		}) => {
			const id = await typeIntoBox(page, list);
			const color = await openFontThenType(page, 'Item typed', ' more');
			await selectLast(page, 5);
			// Real presses, which end the edit in all but one binding, unlike a pick set on the colour box.
			const swatches = inspector(page).locator(
				'[data-pptx-format-section="font"] pptx-ui-color-grid button.swatch',
			);
			await swatches.nth(4).click();
			await expect
				.poll(async () => (await runs(page, id, 'color')).map(([text]) => text))
				.toEqual(['Item typed', ' more']);
			const [, first] = await runs(page, id, 'color');
			await expect(color).toHaveValue(String(first![1]).toLowerCase());
			await swatches.nth(5).click();
			await expect.poll(async () => (await runs(page, id, 'color')).at(-1)![1]).not.toBe(first![1]);
			expect((await runs(page, id, 'color')).map(([text]) => text)).toEqual([
				'Item typed',
				' more',
			]);
			await undo(page);
			await expect.poll(async () => (await runs(page, id, 'color')).at(-1)).toEqual(first);

			// Back on the slide, the pane is about the whole box again.
			if (await editor(page).isVisible()) {
				await editor(page).focus();
				await leave(page);
				await expect(editor(page)).toBeHidden();
			}
			await selectElement(page, elementWithText(page, 'Item typed more'));
			await swatches.nth(5).click();
			await expect.poll(async () => (await runs(page, id, 'color')).length).toBe(1);
		});

		test('a colour dragged in the pane shows on the words that were selected', async ({
			page,
		}) => {
			const id = await typeIntoBox(page, list);
			const color = await openFontThenType(page, 'Item typed', ' more');
			await selectLast(page, 5);
			// The press that opens the picker; its drag reports `input`, then `change`.
			await color.click();
			const pick = (type: 'input' | 'change', hex: string) =>
				color.evaluate(
					(input, [event, value]) => {
						// Past React's value tracking, as the browser's own picker writes it.
						Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(
							input,
							value,
						);
						input.dispatchEvent(new Event(event!, { bubbles: true }));
					},
					[type, hex] as const,
				);
			for (const shade of ['#00ff00', '#0000ff']) {
				await pick('input', shade);
				await expect
					.poll(async () => (await runs(page, id, 'color')).at(-1))
					.toEqual([' more', shade]);
				expect((await runs(page, id, 'color'))[0]![1]).not.toBe(shade);
			}
			await pick('change', '#0000ff');
			await expect
				.poll(async () => (await runs(page, id, 'color')).at(-1))
				.toEqual([' more', '#0000ff']);
			// One step, back to the colour from before the drag.
			await undo(page);
			await expect.poll(async () => (await runs(page, id, 'color')).length).toBe(1);
		});

		test('Escape after a format keeps the text and the format, and leaves the box selected', async ({
			page,
		}) => {
			const id = await typeIntoBox(page, list);
			await page.keyboard.press('ControlOrMeta+b');
			await page.keyboard.type(' more');
			await page.keyboard.press('Escape');
			await expect(editor(page)).toBeHidden();
			await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item typed more', true]]);
			await expect(elementWithText(page, 'Item typed more')).toBeVisible();
			expect(
				await page.evaluate(() =>
					(window as unknown as ViewerWindow).__pptxViewer.getSelectedElementIds(),
				),
			).toEqual([id]);
		});

		test('text deleted after a format stays deleted', async ({ page }) => {
			const id = await typeIntoBox(page, list);
			await page.keyboard.press('ControlOrMeta+b');
			await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item typed', true]]);
			await backspace(page, 6);
			await leave(page);
			await expect(editor(page)).toBeHidden();
			await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item', true]]);
			await expect(elementWithText(page, 'Item')).not.toContainText('typed');
		});

		test('text deleted after a format is turned on and off stays deleted', async ({ page }) => {
			const id = await typeIntoBox(page, list);
			await page.keyboard.press('ControlOrMeta+b');
			await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item typed', true]]);
			await page.keyboard.press('ControlOrMeta+b');
			await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item typed', false]]);
			await backspace(page, 6);
			await leave(page);
			await expect(editor(page)).toBeHidden();
			await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item', false]]);
		});

		test('a format waits for an IME composition to end', async ({ page }) => {
			const id = await typeIntoBox(page, list);
			const input = await page.context().newCDPSession(page);
			await input.send('Input.imeSetComposition', {
				text: 'に',
				selectionStart: 1,
				selectionEnd: 1,
			});
			await expect(editor(page)).toContainText('に');
			await page.getByRole('button', { name: 'Bold', exact: true }).first().click();
			await page.getByRole('button', { name: 'Underline', exact: true }).first().click();
			await expect(editor(page)).toContainText('に');
			await input.send('Input.insertText', { text: '日本' });
			await expect(editor(page)).toContainText('日本');
			// Held during the composition, and run once its characters are in the text.
			await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item typed日本', true]]);
			expect(await runs(page, id, 'underline')).toEqual([['Item typed日本', true]]);
			await page.keyboard.press('ControlOrMeta+End');
			await page.keyboard.type('!');
			await page.keyboard.press('ControlOrMeta+i');
			await leave(page);
			await expect(editor(page)).toBeHidden();
			await expect.poll(() => runs(page, id, 'italic')).toEqual([['Item typed日本!', true]]);
		});

		test('the Home tab centres the typed paragraph', async ({ page }) => {
			const id = await typeIntoBox(page, list);
			await page.getByRole('button', { name: 'Align center', exact: true }).first().click();
			await expect.poll(() => runs(page, id, 'align')).toEqual([['Item typed', 'center']]);
		});

		test('indent and alignment change only the paragraph that holds the caret', async ({
			page,
		}) => {
			const paragraph = list ? { bulletInfo: { char: '•' } } : {};
			const id = await typeIntoBox(page, list, [
				{ text: 'One', ...paragraph },
				{ text: '\n', isParagraphBreak: true },
				{ text: 'Item', ...paragraph },
			]);
			await page.getByRole('button', { name: 'Increase Indent', exact: true }).first().click();
			await page.getByRole('button', { name: 'Increase Indent', exact: true }).first().click();
			await page.getByRole('button', { name: 'Align center', exact: true }).first().click();
			await leave(page);
			await expect(editor(page)).toBeHidden();
			await expect
				.poll(() => paragraphs(page, id))
				.toEqual([
					{ text: 'One', align: undefined, marginLeft: undefined },
					{ text: 'Item typed', align: 'center', marginLeft: 48 },
				]);
		});

		test('a Format pane paragraph field keeps to the paragraph that was being edited', async ({
			page,
		}) => {
			const paragraph = list ? { bulletInfo: { char: '•' } } : {};
			const id = await typeIntoBox(page, list, [
				{ text: 'One', ...paragraph },
				{ text: '\n', isParagraphBreak: true },
				{ text: 'Item', ...paragraph },
			]);
			await leave(page);
			const section = await openFormatSection(page, 'paragraph');
			await elementWithText(page, 'Item typed').dblclick();
			await page.keyboard.press('ControlOrMeta+End');
			const before = section.getByTestId('paragraph-marginLeft');
			await before.click();
			await before.fill('36');
			await before.press('Tab');
			await expect
				.poll(() => paragraphs(page, id))
				.toEqual([
					{ text: 'One', align: undefined, marginLeft: undefined },
					{ text: 'Item typed', align: undefined, marginLeft: 48 },
				]);
			await expect(before).toHaveValue('36');
		});

		test('Enter carries the format on, and the Home tab follows the caret', async ({ page }) => {
			const paragraph = list ? { bulletInfo: { char: '•' } } : {};
			const id = await typeIntoBox(page, list, [
				{ text: 'One', ...paragraph },
				{ text: '\n', isParagraphBreak: true },
				{ text: 'Item', ...paragraph },
			]);
			const center = page.getByRole('button', { name: 'Align center', exact: true }).first();
			await center.click();
			await expect(center).toHaveAttribute('aria-pressed', 'true');
			await page.keyboard.press('Enter');
			await page.keyboard.type('Next');
			await expect(center).toHaveAttribute('aria-pressed', 'true');
			await page.keyboard.press('ControlOrMeta+Home');
			await expect(center).not.toHaveAttribute('aria-pressed', 'true');
			await leave(page);
			await expect(editor(page)).toBeHidden();
			await expect
				.poll(() => paragraphs(page, id))
				.toEqual([
					{ text: 'One', align: undefined, marginLeft: undefined },
					{ text: 'Item typed', align: 'center', marginLeft: undefined },
					{ text: 'Next', align: 'center', marginLeft: undefined },
				]);
		});

		test('the click on another shape that ends the edit selects that shape', async ({ page }) => {
			const id = await typeIntoBox(page, list);
			await elementWithText(page, 'TARGET').click();
			await expect(editor(page)).toBeHidden();
			await expect
				.poll(() =>
					page.evaluate(() => {
						const viewer = (window as unknown as ViewerWindow).__pptxViewer;
						const [selected, ...others] = viewer.getSelectedElementIds();
						const elements = viewer.getSlides()[0]!.elements;
						return [elements.find((el) => el.id === selected)?.text, others.length];
					}),
				)
				.toEqual(['TARGET', 0]);
			expect(await runs(page, id, 'bold')).toEqual([['Item typed', false]]);
		});
	});
}

test.describe('deleting typed text after a format, in other plain text', () => {
	const SHAPES = {
		'several paragraphs': [
			{ text: 'One', style: {} },
			{ text: '\n', style: {}, isParagraphBreak: true },
			{ text: 'Item', style: {} },
		],
		'a field before the text': [
			{
				text: '7',
				style: {},
				fieldType: 'slidenum',
				fieldGuid: '{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}',
			},
			{ text: ' Item', style: {} },
		],
	};
	for (const [name, textSegments] of Object.entries(SHAPES)) {
		test(name, async ({ page }) => {
			const id = await typeIntoBox(page, false, textSegments);
			const text = () => runs(page, id, 'bold').then((all) => all.map(([run]) => run).join(''));
			await page.keyboard.press('ControlOrMeta+b');
			await expect.poll(text).toMatch(/Item typed$/u);
			await backspace(page, 6);
			await leave(page);
			await expect(editor(page)).toBeHidden();
			await expect.poll(text).toMatch(/Item$/u);
		});
	}
});

test.describe('the text on screen follows the model', () => {
	test('after undo, open and closed', async ({ page }) => {
		const id = await typeIntoBox(page, false);
		await page.keyboard.press('ControlOrMeta+b');
		await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item typed', true]]);
		await undo(page);
		await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item', false]]);
		if (await editor(page).isVisible()) {
			await expect(editor(page)).toHaveText('Item');
			await leave(page);
		}
		await expect(editor(page)).toBeHidden();
		await expect(elementWithText(page, 'Item')).toBeVisible();
		await expect(elementWithText(page, 'Item')).not.toContainText('typed');
		expect(await runs(page, id, 'bold')).toEqual([['Item', false]]);
	});

	test('after a change from outside while the editor is open', async ({ page }) => {
		const id = await typeIntoBox(page, false);
		await page.evaluate((elementId) => {
			(window as unknown as ViewerWindow).__pptxViewer.updateElement(elementId, {
				text: 'Elsewhere',
				textSegments: [{ text: 'Elsewhere', style: { bold: false } }],
			});
		}, id);
		await expect.poll(() => runs(page, id, 'bold')).toEqual([['Elsewhere', false]]);
		if (await editor(page).isVisible()) {
			await expect(editor(page)).toHaveText('Elsewhere');
			await leave(page);
		}
		await expect(editor(page)).toBeHidden();
		await expect(elementWithText(page, 'Elsewhere')).toBeVisible();
		expect(await runs(page, id, 'bold')).toEqual([['Elsewhere', false]]);
	});

	test('after Replace just after the editor closed, and its undo', async ({ page }) => {
		const id = await typeIntoBox(page, false);
		await leave(page);
		await expect(editor(page)).toBeHidden();
		await pressShortcut(page, 'Control+h');
		await page.locator('input[placeholder*="Find" i]').first().fill('typed');
		await page.locator('input[placeholder*="Replace with" i]').first().fill('swapped');
		await page.getByRole('button', { name: /^Replace (?:All|all matches)$/u }).click();
		await expect.poll(() => runs(page, id, 'bold')).toEqual([['Item swapped', false]]);
		await expect(elementWithText(page, 'Item swapped')).toBeVisible();
		await undo(page);
		await expect(elementWithText(page, 'Item typed')).toBeVisible();
		await expect(elementWithText(page, 'Item swapped')).toHaveCount(0);
	});
});

test('a format held during a composition never reaches the shape selected next', async ({
	page,
}) => {
	const id = await typeIntoBox(page, false);
	const color = await openFontThenType(page, 'Item typed', ' more');
	// Without `rawXml`: a save rewrites it to an equal form (one paragraph to a list of one).
	const other = await page.evaluate(() => {
		const viewer = (window as unknown as ViewerWindow).__pptxViewer;
		const target = viewer.getSlides()[0]!.elements.find((el) => el.text?.includes('TARGET'))!;
		return { id: target.id, before: JSON.stringify({ ...target, rawXml: undefined }) };
	});
	// Dispatched events, so that the composition ends only after the other shape is selected.
	const surface = (await editor(page).elementHandle())!;
	const compose = (type: string) =>
		surface.evaluate((node, name) => {
			node.dispatchEvent(new CompositionEvent(name, { bubbles: true }));
		}, type);
	await compose('compositionstart');
	await page.getByRole('button', { name: 'Bold', exact: true }).first().click();
	await settleColor(color, '#ff00ff');
	await expect(editor(page)).toContainText('Item typed more');
	await elementWithText(page, 'TARGET').click();
	await expect(editor(page)).toBeHidden();
	const selected = () =>
		page.evaluate(() => (window as unknown as ViewerWindow).__pptxViewer.getSelectedElementIds());
	await expect.poll(selected).toEqual([other.id]);
	await compose('compositionend');
	// Any call still held runs in a later task; let those go by.
	await page.evaluate(() => new Promise((resolve) => setTimeout(resolve, 100)));
	const after = await page.evaluate(
		(otherId) =>
			JSON.stringify({
				...(window as unknown as ViewerWindow).__pptxViewer
					.getSlides()[0]!
					.elements.find((el) => el.id === otherId),
				rawXml: undefined,
			}),
		other.id,
	);
	expect(after).toBe(other.before);
	const text = (await runs(page, id, 'bold')).map(([run]) => run).join('');
	expect(text).toBe('Item typed more');
});
