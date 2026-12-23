/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * With several elements selected, an edit in the Format pane changes every selected element that
 * supports the field, as one undo step. A control describes its change, and the shared planner
 * evaluates it for the primary and for the rest of the selection alike, in all five bindings. Only
 * the changed fields travel, so an outline edit leaves each fill alone.
 *
 * Run: bunx playwright test format-pane-multi-selection
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { inspector, loadDeck, selectElement, elementWithText, settledBox } from './support/deck';
import { openFormatSection, settleColor } from './support/format-pane';
import { chooseSelectValue, expectSelectValue } from './support/select-control';

test.use({ viewport: { width: 1440, height: 900 } });

interface FontFacts {
	color?: string;
	fontSize?: number;
}

/** The parts of a model element these specs read. */
interface ModelElement {
	id: string;
	text?: string;
	shapeStyle?: {
		fillMode?: string;
		fillColor?: string;
		fillColorRef?: unknown;
		strokeWidth?: number;
	};
	textStyle?: FontFacts;
	textSegments?: { style?: FontFacts }[];
}

/** The viewer handle every demo puts on `window`. */
interface ViewerWindow {
	__pptxViewer: {
		getSlides(): { elements: ModelElement[] }[];
		updateElement(id: string, patch: Record<string, unknown>): void;
		undo(): void;
	};
}

interface StyleFacts {
	id: string;
	text: string;
	fillMode: string | undefined;
	strokeWidth: number | undefined;
}

/** The first two elements of slide 1 that carry a shape style and text, as the model holds them. */
function shapeFacts(page: Page): Promise<StyleFacts[]> {
	return page.evaluate(() => {
		const viewer = (window as unknown as ViewerWindow).__pptxViewer;
		return viewer
			.getSlides()[0]!
			.elements.filter(
				(el) => el.shapeStyle && typeof el.text === 'string' && el.text.trim() !== '',
			)
			.slice(0, 2)
			.map((el) => ({
				id: el.id,
				text: el.text ?? '',
				fillMode: el.shapeStyle?.fillMode,
				strokeWidth: el.shapeStyle?.strokeWidth,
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
	await page.evaluate(() => (window as unknown as ViewerWindow).__pptxViewer.undo());
	await expect
		.poll(async () => (await shapeFacts(page)).map((el) => el.strokeWidth))
		.toEqual(before.map((el) => el.strokeWidth));
	expect((await shapeFacts(page)).map((el) => el.fillMode)).toEqual(['none', 'none']);
	await page.evaluate(() => (window as unknown as ViewerWindow).__pptxViewer.undo());
	await expect
		.poll(async () => (await shapeFacts(page)).map((el) => el.fillMode))
		.toEqual(before.map((el) => el.fillMode));
});

test('the shown value of a mixed field is given to both shapes', async ({ page }) => {
	await loadDeck(page);
	const [first, second] = await shapeFacts(page);
	await page.evaluate(
		([a, b]) => {
			const viewer = (window as unknown as ViewerWindow).__pptxViewer;
			for (const [id, strokeWidth] of [
				[a!, 3],
				[b!, 9],
			] as const) {
				const style = viewer.getSlides()[0]!.elements.find((el) => el.id === id)?.shapeStyle;
				viewer.updateElement(id, {
					shapeStyle: { ...style, strokeColor: '#ff0000', strokeWidth },
				});
			}
		},
		[first!.id, second!.id],
	);
	const needle = (text: string): string => text.trim().split('\n')[0]!.slice(0, 20);
	await selectElement(page, elementWithText(page, needle(first!.text)));
	const box = await settledBox(
		elementWithText(page, needle(second!.text)),
		'the second shape has no bounding box',
	);
	await page.keyboard.down('Shift');
	await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
	await page.keyboard.up('Shift');
	const outline = await openFormatSection(page, 'outline');
	const apply = outline.getByRole('button', { name: /width: apply to all/iu });
	await apply.click();
	await expect
		.poll(async () => new Set((await shapeFacts(page)).map((el) => el.strokeWidth)).size)
		.toBe(1);
	await expect(apply).toBeHidden();
	await page.evaluate(() => (window as unknown as ViewerWindow).__pptxViewer.undo());
	await expect
		.poll(async () => (await shapeFacts(page)).map((el) => el.strokeWidth))
		.toEqual([3, 9]);
});

interface RichFacts {
	id: string;
	fillColor: string | undefined;
	fillMode: string | undefined;
	hasRef: boolean;
	textColor: string | undefined;
	runColors: (string | undefined)[];
	fontSize: number | undefined;
	runSizes: (number | undefined)[];
}

/** The first two shapes with text, with the fill and font facts the Format pane edits. */
function richFacts(page: Page): Promise<RichFacts[]> {
	return page.evaluate(() => {
		const viewer = (window as unknown as ViewerWindow).__pptxViewer;
		return viewer
			.getSlides()[0]!
			.elements.filter(
				(el) => el.shapeStyle && typeof el.text === 'string' && el.text.trim() !== '',
			)
			.slice(0, 2)
			.map((el) => ({
				id: el.id,
				fillColor: el.shapeStyle?.fillColor?.toLowerCase(),
				fillMode: el.shapeStyle?.fillMode,
				hasRef: Boolean(el.shapeStyle?.fillColorRef),
				textColor: el.textStyle?.color?.toLowerCase(),
				runColors: (el.textSegments ?? []).map((segment) => segment.style?.color?.toLowerCase()),
				fontSize: el.textStyle?.fontSize,
				runSizes: (el.textSegments ?? []).map((segment) => segment.style?.fontSize),
			}));
	});
}

test('a solid colour pick, a native colour drag and a font size reach both shapes', async ({
	page,
}) => {
	await loadDeck(page);
	const [first, second] = await shapeFacts(page);
	const needle = (text: string): string => text.trim().split('\n')[0]!.slice(0, 20);
	// The second shape starts on a theme-linked gradient, which a solid pick must replace.
	await page.evaluate((id) => {
		const viewer = (window as unknown as ViewerWindow).__pptxViewer;
		const el = viewer.getSlides()[0]!.elements.find((e) => e.id === id);
		viewer.updateElement(id, {
			shapeStyle: {
				...el?.shapeStyle,
				fillMode: 'gradient',
				fillColorRef: { schemeClr: 'accent1' },
			},
		});
	}, second!.id);
	await selectElement(page, elementWithText(page, needle(first!.text)));
	const box = await settledBox(
		elementWithText(page, needle(second!.text)),
		'the second shape has no bounding box',
	);
	await page.keyboard.down('Shift');
	await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
	await page.keyboard.up('Shift');
	await expect(inspector(page)).toBeVisible();

	// A native colour drag settles on blue: the primary and the gradient shape turn solid blue.
	const fill = await openFormatSection(page, 'fill');
	const kind = fill.locator('[data-testid="fill-mode"]').first();
	await chooseSelectValue(page, kind, 'solid');
	const picker = fill.locator('input[type="color"]').first();
	await picker.evaluate((element) => {
		const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set;
		for (const shade of ['#00ff00', '#0000ff']) {
			setter?.call(element, shade);
			element.dispatchEvent(new Event('input', { bubbles: true }));
		}
		element.dispatchEvent(new Event('change', { bubbles: true }));
	});
	await expect
		.poll(async () =>
			(await richFacts(page)).map((el) => [el.fillColor, el.fillMode, el.hasRef].join('|')),
		)
		.toEqual(['#0000ff|solid|false', '#0000ff|solid|false']);

	// A text colour pick reaches both shapes.
	const font = await openFormatSection(page, 'font');
	await settleColor(font.locator('input[type="color"]').first(), '#ff00ff');
	// Body and runs alike: the primary gets the same change as the other.
	await expect
		.poll(async () =>
			(await richFacts(page)).map((el) => [...new Set([el.textColor, ...el.runColors])].join()),
		)
		.toEqual(['#ff00ff', '#ff00ff']);

	// A font size, where the pane has the field, reaches the body style and the runs of both.
	const size = font.locator('input[type="number"]:not([data-testid])').first();
	if ((await size.count()) > 0 && (await size.getAttribute('aria-label')) === null) {
		await size.fill('40');
		await size.press('Enter');
		await expect
			.poll(
				async () =>
					new Set((await richFacts(page)).flatMap((el) => [el.fontSize, ...el.runSizes])).size,
			)
			.toBe(1);
	}
});

type ShapeStyle = Record<string, unknown>;

/**
 * Give the first two text shapes `styles`, then select both, clicking `order[0]` first. Which of
 * the two is then the primary differs between the bindings, so each spec runs both orders.
 */
async function selectStyledPair(
	page: Page,
	styles: [ShapeStyle, ShapeStyle],
	order: readonly [number, number],
): Promise<() => Promise<ShapeStyle[]>> {
	await loadDeck(page);
	const pair = await shapeFacts(page);
	await page.evaluate(
		(entries) => {
			const viewer = (window as unknown as ViewerWindow).__pptxViewer;
			for (const [id, shapeStyle] of entries) {
				viewer.updateElement(id, { shapeStyle });
			}
		},
		pair.map((el, index) => [el.id, styles[index]!] as const),
	);
	const needle = (index: number): string => pair[index]!.text.trim().split('\n')[0]!.slice(0, 20);
	await selectElement(page, elementWithText(page, needle(order[0])));
	const box = await settledBox(
		elementWithText(page, needle(order[1])),
		'the other shape has no bounding box',
	);
	await page.keyboard.down('Shift');
	await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
	await page.keyboard.up('Shift');
	await expect(inspector(page)).toBeVisible();
	return () =>
		page.evaluate(
			(ids) => {
				const { elements } = (window as unknown as ViewerWindow).__pptxViewer.getSlides()[0]!;
				return ids.map((id) => elements.find((el) => el.id === id)?.shapeStyle ?? {});
			},
			pair.map((el) => el.id),
		);
}

for (const order of [
	[0, 1],
	[1, 0],
] as const) {
	const name = `selected ${order[0] === 0 ? 'in order' : 'in reverse'}`;

	test(`an outline colour gives the bare shape a line and keeps the wide one, ${name}`, async ({
		page,
	}) => {
		const styles = await selectStyledPair(
			page,
			[
				{ fillMode: 'solid', fillColor: '#ffffff', strokeWidth: 0 },
				{ fillMode: 'solid', fillColor: '#eeeeee', strokeColor: '#000000', strokeWidth: 5 },
			],
			order,
		);
		const outline = await openFormatSection(page, 'outline');
		await settleColor(outline.locator('input[type="color"]').first(), '#ff0000');
		await expect
			.poll(async () => (await styles()).map((el) => String(el.strokeColor).toLowerCase()))
			.toEqual(['#ff0000', '#ff0000']);
		const [bare, wide] = await styles();
		expect(bare!.strokeWidth as number).toBeGreaterThan(0);
		expect(wide!.strokeWidth).toBe(5);
		expect([bare!.fillColor, wide!.fillColor]).toEqual(['#ffffff', '#eeeeee']);

		// One undo step takes both back.
		await page.evaluate(() => (window as unknown as ViewerWindow).__pptxViewer.undo());
		await expect
			.poll(async () => (await styles()).map((el) => [el.strokeColor ?? null, el.strokeWidth]))
			.toEqual([
				[null, 0],
				['#000000', 5],
			]);
	});

	test(`a fill transparency leaves each shape its own kind of fill, ${name}`, async ({ page }) => {
		const styles = await selectStyledPair(
			page,
			[
				{ fillMode: 'solid', fillColor: '#4472c4' },
				{
					fillMode: 'gradient',
					fillColor: '#4472c4',
					fillGradientType: 'linear',
					fillGradientAngle: 90,
					fillGradientStops: [
						{ color: '#4472c4', position: 0 },
						{ color: '#ffffff', position: 100 },
					],
				},
			],
			order,
		);
		const fill = await openFormatSection(page, 'fill');
		const slider = fill.locator('[data-testid="fill-opacity"]').first();
		await slider.focus();
		await slider.press('Home');
		await expect
			.poll(async () => (await styles()).map((el) => [el.fillMode, el.fillOpacity]))
			.toEqual([
				['solid', 0],
				['gradient', 0],
			]);
		await page.evaluate(() => (window as unknown as ViewerWindow).__pptxViewer.undo());
		await expect
			.poll(async () => (await styles()).map((el) => [el.fillMode, el.fillOpacity ?? 1]))
			.toEqual([
				['solid', 1],
				['gradient', 1],
			]);
	});
}

for (const order of [
	[0, 1],
	[1, 0],
] as const) {
	const name = `selected ${order[0] === 0 ? 'in order' : 'in reverse'}`;

	test(`the Home tab and its shortcuts format the text of both shapes, ${name}`, async ({
		page,
	}) => {
		const style = { fillMode: 'solid', fillColor: '#ffffff' };
		await selectStyledPair(page, [style, style], order);
		const ids = (await shapeFacts(page)).map((el) => el.id);
		const facts = (member: 'underline' | 'fontSize'): Promise<unknown[]> =>
			page.evaluate(
				([key, wanted]) => {
					const { elements } = (window as unknown as ViewerWindow).__pptxViewer.getSlides()[0]!;
					return wanted.map((id) => {
						const segments = elements.find((el) => el.id === id)?.textSegments ?? [];
						return (segments[0]?.style as Record<string, unknown> | undefined)?.[key];
					});
				},
				[member, ids] as const,
			);
		const sizes = (await facts('fontSize')) as number[];

		await page.locator('[data-ribbon-control="home.font.underline"]').first().click();
		await expect.poll(() => facts('underline')).toEqual([true, true]);
		await page.keyboard.press('ControlOrMeta+Shift+>');
		await expect
			.poll(async () => ((await facts('fontSize')) as number[]).map((size, i) => size > sizes[i]!))
			.toEqual([true, true]);

		// Each command is one undo step for both shapes.
		const undo = () => page.evaluate(() => (window as unknown as ViewerWindow).__pptxViewer.undo());
		await undo();
		await expect.poll(() => facts('fontSize')).toEqual(sizes);
		expect(await facts('underline')).toEqual([true, true]);
		await undo();
		await expect.poll(async () => (await facts('underline')).map(Boolean)).toEqual([false, false]);
	});
}
