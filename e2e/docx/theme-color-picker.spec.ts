import { expect, test, type Locator } from '@playwright/test';
import JSZip from 'jszip';
import { dialogByHeading, newDocument, reveal } from './helpers';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';

/** Column `column` of the open Theme Colors grid: its base swatch, then its five variants. */
const themeSwatch = (editor: Locator, column: number, row: number) =>
	editor
		.locator(`.color-grid office-ui-color-grid [data-source="theme"][data-column="${column}"]`)
		.nth(row);

/** Opens the colour menu of the dialog field labelled `label` and picks a Theme Colors swatch. */
async function pickTheme(
	editor: Locator,
	dialog: Locator,
	label: string,
	column: number,
	row: number,
) {
	await dialog
		.getByLabel(label, { exact: true })
		.locator('xpath=..')
		.getByRole('button', { name: 'Theme Colors', exact: true })
		.click();
	await themeSwatch(editor, column, row).click();
}

/** The attributes of the first `w:<local>` element that has `w:<theme>`, from `xml`. */
const attrsOf = (xml: string, local: string, theme: string) => {
	const tag = new RegExp(`<w:${local} [^>]*w:${theme}="[^"]+"[^>]*/>`).exec(xml)?.[0] ?? '';
	return Object.fromEntries([...tag.matchAll(/w:(\w+)="([^"]*)"/g)].map((m) => [m[1], m[2]]));
};

const savedXml = async (editor: Locator) => {
	const bytes = await editor.evaluate(async (element) =>
		Array.from(new Uint8Array(await (await (element as DocxEditorElement).save()).arrayBuffer())),
	);
	return (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml')!.async('string');
};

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

	test(`${framework}: dialog colours and Page Color store theme references`, async ({ page }) => {
		await page.setViewportSize({ width: 1700, height: 900 });
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		const surface = editor.locator('.ProseMirror').first();
		await surface.click();
		await page.keyboard.type('Dialog colours');
		await page.keyboard.press('Control+A');

		// Font dialog: Font color Accent 1, single underline in Accent 2, Darker 25%.
		await editor.getByRole('tab', { name: 'Home', exact: true }).click();
		const launcher = editor.getByRole('button', { name: 'Font settings', exact: true });
		await reveal(editor, launcher);
		await launcher.click();
		const font = dialogByHeading(editor, 'Font');
		await pickTheme(editor, font, 'Font color', 4, 0);
		await font
			.getByRole('combobox', { name: 'Underline style', exact: true })
			.selectOption('single');
		await pickTheme(editor, font, 'Underline color', 5, 4);
		// Escape closes the colour menu and leaves the dialog open.
		await font
			.getByLabel('Font color', { exact: true })
			.locator('xpath=..')
			.getByRole('button', { name: 'Theme Colors', exact: true })
			.click();
		await expect(editor.locator('.color-grid')).toHaveCount(1);
		await page.keyboard.press('Escape');
		await expect(editor.locator('.color-grid')).toHaveCount(0);
		await expect(font).toBeVisible();
		await font.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(font).toBeHidden();

		// Borders and Shading: a top border in Accent 1, Darker 25% over an Accent 6, Lighter 80% fill.
		const menu = editor.getByRole('combobox', { name: 'Borders', exact: true });
		await reveal(editor, menu);
		await menu.focus();
		await menu.press('Enter');
		await editor.getByRole('menuitem', { name: 'Borders and Shading…' }).click();
		const borders = dialogByHeading(editor, 'Borders and Shading');
		await borders.getByRole('checkbox', { name: 'Top', exact: true }).check();
		await borders.getByRole('checkbox', { name: 'Automatic', exact: true }).uncheck();
		await pickTheme(editor, borders, 'Color', 4, 4);
		await borders.getByRole('checkbox', { name: 'No Color', exact: true }).uncheck();
		await pickTheme(editor, borders, 'Fill', 9, 1);
		await borders.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(borders).toBeHidden();

		// Page Borders: a box in Accent 2, Lighter 60%; Page Color: Accent 1, Lighter 80%.
		await editor.getByRole('tab', { name: 'Design', exact: true }).click();
		await editor.getByRole('button', { name: 'Page borders', exact: true }).click();
		const pageBorders = dialogByHeading(editor, 'Page borders');
		await pageBorders.getByRole('combobox', { name: 'Setting', exact: true }).selectOption('box');
		await pageBorders.getByRole('checkbox', { name: 'Automatic', exact: true }).uncheck();
		await pickTheme(editor, pageBorders, 'Color', 5, 2);
		await pageBorders.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(pageBorders).toBeHidden();
		const caret = editor.locator('[aria-label="Page color"] + [data-split-caret]');
		await reveal(editor, caret);
		await caret.click();
		await themeSwatch(editor, 4, 1).click();
		const paper = editor.getByLabel('Document page', { exact: true });
		await expect(paper).toHaveCSS('background-color', 'rgb(217, 226, 243)');

		await editor.getByRole('button', { name: 'Colors', exact: true }).click();
		await editor
			.getByRole('menu', { name: 'Colors', exact: true })
			.getByRole('menuitemradio', { name: 'Grayscale', exact: true })
			.click();
		const background = () => paper.evaluate((element) => getComputedStyle(element).backgroundColor);
		await expect.poll(async () => isGrey(await background())).toBe(true);

		const xml = await savedXml(editor);
		expect(attrsOf(xml, 'color', 'themeColor')).toMatchObject({ themeColor: 'accent1' });
		expect(attrsOf(xml, 'u', 'themeColor')).toMatchObject({
			val: 'single',
			themeColor: 'accent2',
			themeShade: 'BF',
		});
		expect(attrsOf(xml, 'top', 'themeColor')).toMatchObject({
			themeColor: 'accent1',
			themeShade: 'BF',
		});
		expect(attrsOf(xml, 'shd', 'themeFill')).toMatchObject({
			themeFill: 'accent6',
			themeFillTint: '33',
		});
		const pageBorder = /<w:pgBorders[^>]*>.*?<\/w:pgBorders>/.exec(xml)?.[0] ?? '';
		expect(attrsOf(pageBorder, 'top', 'themeColor')).toMatchObject({
			themeColor: 'accent2',
			themeTint: '66',
		});
		const pageColor = attrsOf(xml, 'background', 'themeColor');
		expect(pageColor).toMatchObject({ themeColor: 'accent1', themeTint: '33' });
		// Saved after the theme change, the cached page colour is the Grayscale theme's.
		expect(pageColor.color).toMatch(/^([0-9A-F]{2})\1\1$/);
	});
}
