import { expect, test, type Locator } from '@playwright/test';
import JSZip from 'jszip';
import { newDocument, reveal } from './helpers';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';

/** Column `column` of the open Theme Colors grid: its base swatch, then its five variants. */
const themeSwatch = (editor: Locator, column: number, row: number) =>
	editor
		.locator(`.color-grid office-ui-color-grid [data-source="theme"][data-column="${column}"]`)
		.nth(row);

const isGrey = (value: string) => {
	const [r, g, b] = value.match(/\d+/g)!.map(Number);
	return r === g && g === b;
};

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: Theme Colors store theme references that follow the theme`, async ({
		page,
	}) => {
		await page.setViewportSize({ width: 1700, height: 900 });
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		const surface = editor.locator('.ProseMirror').first();
		await surface.click();
		await page.keyboard.type('Themed text');
		await page.keyboard.press('Control+A');
		await page.keyboard.press('Control+U');

		// Underline color > Accent 1.
		await editor.locator('select[title="Underline style"]').selectOption('color');
		await themeSwatch(editor, 4, 0).click();
		// Font color > Accent 1, Lighter 80%.
		const fontCaret = editor.locator('[aria-label="Font color"] + [data-split-caret]');
		await reveal(editor, fontCaret);
		await fontCaret.click();
		await themeSwatch(editor, 4, 1).click();
		// Shading > Accent 2, Darker 25%.
		const shadingCaret = editor.locator('[aria-label="Shading"] + [data-split-caret]');
		await reveal(editor, shadingCaret);
		await shadingCaret.click();
		await themeSwatch(editor, 5, 4).click();

		const paragraph = surface.locator('p').first();
		const text = paragraph.locator('span', { hasText: 'Themed text' }).last();
		const style = (locator: Locator, property: 'color' | 'backgroundColor') =>
			locator.evaluate((element, name) => getComputedStyle(element)[name as 'color'], property);
		await expect.poll(() => style(text, 'color')).toBe('rgb(217, 226, 243)');
		await expect.poll(() => style(paragraph, 'backgroundColor')).toBe('rgb(196, 89, 17)');

		await editor.getByRole('tab', { name: 'Design', exact: true }).click();
		await editor.getByRole('button', { name: 'Colors', exact: true }).click();
		await editor
			.getByRole('menu', { name: 'Colors', exact: true })
			.getByRole('menuitemradio', { name: 'Grayscale', exact: true })
			.click();
		await expect.poll(async () => isGrey(await style(text, 'color'))).toBe(true);
		await expect.poll(async () => isGrey(await style(paragraph, 'backgroundColor'))).toBe(true);

		const bytes = await editor.evaluate(async (element) =>
			Array.from(new Uint8Array(await (await (element as DocxEditorElement).save()).arrayBuffer())),
		);
		const xml = await (
			await JSZip.loadAsync(new Uint8Array(bytes))
		)
			.file('word/document.xml')!
			.async('string');
		const attrs = (local: string, theme: string) => {
			const tag = new RegExp(`<w:${local} [^>]*w:${theme}="[^"]+"[^>]*/>`).exec(xml)?.[0] ?? '';
			return Object.fromEntries([...tag.matchAll(/w:(\w+)="([^"]*)"/g)].map((m) => [m[1], m[2]]));
		};
		const color = attrs('color', 'themeColor');
		expect(color).toMatchObject({ themeColor: 'accent1', themeTint: '33' });
		const underline = attrs('u', 'themeColor');
		expect(underline).toMatchObject({ val: 'single', themeColor: 'accent1' });
		const shading = attrs('shd', 'themeFill');
		expect(shading).toMatchObject({ themeFill: 'accent2', themeFillShade: 'BF' });
		// Saved after the theme change, the cached colours are the Grayscale theme's.
		for (const value of [color.val, underline.color, shading.fill])
			expect(value).toMatch(/^([0-9A-F]{2})\1\1$/);
	});
}
