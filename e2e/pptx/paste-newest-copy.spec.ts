/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
/**
 * What a paste takes when something was copied in the viewer and something elsewhere: the newer of
 * the two, for Ctrl+V and the Paste button. And what a pasted table keeps in another file: its style.
 *
 * Run: bunx playwright test paste-newest-copy
 */
import { readFile } from 'node:fs/promises';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';

import { selectTableCell } from './support/context-menu';
import { elementWithText, fixture, loadDeck, selectElement, slideStage } from './support/deck';
import { backstage } from './support/exports';
import { pressShortcut } from './support/keyboard';

/** A one-slide deck holding exactly two shapes, "SOURCE" and "TARGET". */
const TWO_SHAPES = fixture('format-painter.pptx');
const STYLE = '{C0FFEE00-1111-2222-3333-444455556666}';

test.use({ viewport: { width: 1440, height: 900 } });
test.beforeEach(async ({ context }) => {
	await context.grantPermissions(['clipboard-read', 'clipboard-write']);
});

/** The person goes to another application, copies `text` there when it is given, and comes back. */
async function visitAnotherApplication(page: Page, text?: string): Promise<void> {
	await page.evaluate(async (copied) => {
		if (copied !== undefined) await navigator.clipboard.writeText(copied);
		window.dispatchEvent(new Event('blur'));
	}, text);
}

const texts = (page: Page) =>
	page.evaluate(() =>
		window.__pptxViewer
			.getElements(window.__pptxViewer.getActiveSlideIndex())
			.map((element) => `${element.type}: ${(element as { text?: string }).text ?? ''}`.trim()),
	);
/** Copy the selection and wait until its picture has reached the clipboard. */
async function copySelection(page: Page): Promise<void> {
	await page.evaluate(() => navigator.clipboard.writeText('before'));
	await pressShortcut(page, 'ControlOrMeta+c');
	await expect
		.poll(
			() =>
				page.evaluate(async () => {
					const items = await navigator.clipboard.read();
					return items.flatMap((item) => [...item.types]);
				}),
			{ timeout: 15_000 },
		)
		.toContain('image/png');
}
const pasteButton = (page: Page) => page.locator('[data-ribbon-control="home.clipboard.paste"]');

test('Ctrl+V and the Paste button take the newer copy', async ({ page }) => {
	await loadDeck(page, TWO_SHAPES);
	const before = await texts(page);
	const shape = before.find((text) => text.includes('SOURCE'))!;
	await selectElement(page, elementWithText(page, 'SOURCE'));
	await copySelection(page);

	// Nothing else was copied: it is the shape itself, not its picture or its text.
	await visitAnotherApplication(page);
	await pressShortcut(page, 'ControlOrMeta+v');
	await expect.poll(() => texts(page)).toEqual([...before, shape]);

	await visitAnotherApplication(page, 'Copied elsewhere');
	await pressShortcut(page, 'ControlOrMeta+v');
	const withText = [...before, shape, 'text: Copied elsewhere'];
	await expect.poll(() => texts(page)).toEqual(withText);
	await pasteButton(page).click();
	await expect.poll(() => texts(page)).toEqual([...withText, 'text: Copied elsewhere']);

	// A copy made here after that wins again.
	await selectElement(page, elementWithText(page, 'TARGET'));
	await copySelection(page);
	await pasteButton(page).click();
	const target = before.find((text) => text.includes('TARGET'))!;
	await expect.poll(async () => (await texts(page)).at(-1)).toBe(target);
	await expect.poll(async () => (await texts(page)).length).toBe(withText.length + 2);
});

test('a shape without text is known by its picture', async ({ page }) => {
	await loadDeck(page, TWO_SHAPES);
	await selectElement(page, elementWithText(page, 'SOURCE'));
	await page.evaluate(() => {
		const api = window.__pptxViewer;
		const shape = api
			.getElements(api.getActiveSlideIndex())
			.find((element) => (element as { text?: string }).text === 'SOURCE')!;
		api.updateElement(shape.id, { text: '', textSegments: [] } as never);
	});
	await expect(elementWithText(page, 'SOURCE')).toHaveCount(0);
	const before = await texts(page);
	await copySelection(page);
	await visitAnotherApplication(page);
	await pressShortcut(page, 'ControlOrMeta+v');
	await expect.poll(async () => (await texts(page)).length).toBe(before.length + 1);
	expect(await texts(page)).not.toContain('image:');

	// The same picture, changed in an image editor.
	await page.evaluate(async () => {
		const [item] = await navigator.clipboard.read();
		const bitmap = await createImageBitmap(await item!.getType('image/png'));
		const canvas = document.createElement('canvas');
		canvas.width = bitmap.width;
		canvas.height = bitmap.height;
		const context = canvas.getContext('2d')!;
		context.drawImage(bitmap, 0, 0);
		context.fillStyle = '#ff00ff';
		context.fillRect(10, 10, 12, 12);
		const blob = await new Promise<Blob>((resolve) => canvas.toBlob((png) => resolve(png!)));
		await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
		window.dispatchEvent(new Event('blur'));
	});
	await pressShortcut(page, 'ControlOrMeta+v');
	await expect.poll(async () => (await texts(page)).at(-1)).toMatch(/^(?:image|picture):/u);
});

test('a table keeps its custom style when it is pasted into another file', async ({ page }) => {
	const zip = await JSZip.loadAsync(await readFile(fixture('table-styling.pptx')));
	const edit = async (part: string, change: (xml: string) => string) =>
		zip.file(part, change(await zip.file(part)!.async('string')));
	await edit('ppt/tableStyles.xml', (xml) =>
		xml.replace(
			'</a:tblStyleLst>',
			`<a:tblStyle styleId="${STYLE}" styleName="Brand"><a:wholeTbl><a:tcTxStyle/><a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:srgbClr val="FF00AA"/></a:solidFill></a:fill></a:tcStyle></a:wholeTbl></a:tblStyle></a:tblStyleLst>`,
		),
	);
	await edit('ppt/slides/slide1.xml', (xml) =>
		xml.replace(/<a:tableStyleId>[^<]*/u, `<a:tableStyleId>${STYLE}`),
	);
	const mimeType = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
	await page.goto('./');
	await page.locator('#file-input').setInputFiles({
		name: 'Brand.pptx',
		mimeType,
		buffer: await zip.generateAsync({ type: 'nodebuffer' }),
	});
	const cell = slideStage(page).locator('td').first();
	await cell.waitFor();
	// A selected cell gives Ctrl+C another meaning; the command copies the table.
	await selectTableCell(page, cell);
	await page.locator('[data-ribbon-control="home.clipboard.copy"]').click();

	await page
		.getByRole('toolbar', { name: 'Presentation toolbar' })
		.getByRole('tab', { name: 'File', exact: true })
		.click();
	await backstage(page)
		.getByRole('button', { name: /^open$/iu })
		.first()
		.click();
	const [chooser] = await Promise.all([
		page.waitForEvent('filechooser'),
		backstage(page)
			.getByRole('button', { name: /browse this device/iu })
			.first()
			.click(),
	]);
	await chooser.setFiles(TWO_SHAPES);
	await expect(elementWithText(page, 'TARGET')).toBeVisible();
	await expect(slideStage(page).locator('td')).toHaveCount(0);

	await pasteButton(page).click();
	await expect
		.poll(() =>
			slideStage(page)
				.locator('td')
				.evaluateAll((cells) => cells.map((cell) => getComputedStyle(cell).backgroundColor)),
		)
		.toContain('rgb(255, 0, 170)');
	const saved = await page.evaluate(async () => {
		const bytes = await window.__pptxViewer.getContent();
		let text = '';
		for (const byte of new Uint8Array(bytes)) text += String.fromCharCode(byte);
		return btoa(text);
	});
	const archive = await JSZip.loadAsync(saved, { base64: true });
	const styles = await archive.file('ppt/tableStyles.xml')!.async('string');
	expect(styles).toContain(STYLE);
	expect(styles).toContain('FF00AA');
	expect(await archive.file('ppt/slides/slide1.xml')!.async('string')).toContain(STYLE);
});
