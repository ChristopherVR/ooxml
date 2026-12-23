import { expect, test, type Page } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { demoReady, dialogByHeading, newDocument, reopenDocument, saveButton } from './helpers';

test.describe.configure({ mode: 'parallel' });

// The list of loaded files ends at 250 by default, which some demos reach before the tab opens.
test.beforeEach(({ page }) =>
	page.addInitScript(() => performance.setResourceTimingBufferSize(4000)),
);

const requestedDesignAssets = (page: Page) =>
	page.evaluate(() => {
		const files = performance.getEntriesByType('resource').map(({ name }) => name);
		return {
			gallery: files.some((name) => /design-gallery-/.test(name)),
			presets: files.some((name) => /theme-gallery-/.test(name)),
		};
	});

for (const framework of ['react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`Word Design preloads in the ${framework} demo on tab selection`, async ({ page }) => {
		await page.goto(`/?framework=${framework}`);
		await demoReady(page);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		expect(await requestedDesignAssets(page)).toEqual({ gallery: false, presets: false });
		await editor.getByRole('tab', { name: 'Design', exact: true }).click();
		await expect.poll(() => requestedDesignAssets(page)).toEqual({ gallery: true, presets: true });
		await editor.getByRole('button', { name: 'Themes', exact: true }).click();
		await expect(editor.getByRole('menuitemradio', { name: 'Banded', exact: true })).toBeVisible();
	});
}

test('Word Design previews, applies, undoes and reopens design choices', async ({ page }) => {
	await page.goto('/?framework=vanilla');
	await demoReady(page);
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const surface = editor.locator('.ProseMirror').first();
	await surface.fill('Theme sample');
	expect(await requestedDesignAssets(page)).toEqual({ gallery: false, presets: false });
	await editor.getByRole('tab', { name: 'Design', exact: true }).click();
	await expect.poll(() => requestedDesignAssets(page)).toEqual({ gallery: true, presets: true });
	await expect(editor.getByRole('button', { name: 'Set as Default', exact: true })).toBeDisabled();

	const choose = async (name: string, choice: string) => {
		await editor.getByRole('button', { name, exact: true }).click();
		const menu = editor.getByRole('menu', { name, exact: true });
		await menu.getByRole('menuitemradio', { name: choice, exact: true }).click();
	};
	await choose('Themes', 'Facet');
	await choose('Fonts', 'Georgia');
	await expect(surface.locator('p')).toHaveCSS('font-family', /Georgia/);
	await choose('Colors', 'Grayscale');
	await choose('Effects', 'Top Shadow');

	const spacing = editor.getByRole('button', { name: 'Paragraph spacing', exact: true });
	await spacing.focus();
	await spacing.press('Enter');
	const double = editor.getByRole('menuitemradio', { name: 'Double', exact: true });
	await double.press('End');
	await page.keyboard.press('ArrowUp');
	await expect(double).toBeFocused();
	await double.press('Enter');
	await expect(surface.locator('p')).toHaveCSS('line-height', '35.2px');

	const undo = editor.locator('.qat').getByRole('button', { name: 'Undo', exact: true });
	const redo = editor.locator('.qat').getByRole('button', { name: 'Redo', exact: true });
	await undo.click();
	await expect(surface.locator('p')).not.toHaveCSS('line-height', '35.2px');
	await redo.click();
	await expect(surface.locator('p')).toHaveCSS('line-height', '35.2px');

	const downloaded = page.waitForEvent('download');
	await saveButton(page).click();
	const download = await downloaded;
	const path = await download.path();
	if (!path) throw new Error('Saved document has no download path');
	const bytes = await readFile(path);
	const zip = await JSZip.loadAsync(bytes);
	const theme = await zip.file('word/theme/theme1.xml')?.async('string');
	expect(theme).toContain('name="Grayscale"');
	expect(theme).toContain('typeface="Georgia"');
	expect(theme).toContain('name="Top Shadow"');
	await reopenDocument(page, 'Design test.docx', bytes);
	await expect(surface).toContainText('Theme sample');
	await expect(surface.locator('p')).toHaveCSS('font-family', /Georgia/);
	await expect(surface.locator('p')).toHaveCSS('line-height', '35.2px');
});

test('Word navigates theme rows and confirms deletion of custom schemes', async ({ page }) => {
	await page.goto('/?framework=vanilla');
	await demoReady(page);
	await newDocument(page);
	const editor = page.locator('docx-editor');
	await editor.getByRole('tab', { name: 'Design', exact: true }).click();
	const themes = editor.getByRole('button', { name: 'Themes', exact: true });
	await themes.click();
	const items = editor
		.getByRole('menu', { name: 'Themes', exact: true })
		.getByRole('menuitemradio');
	await items.first().focus();
	await page.keyboard.press('ArrowDown');
	await expect(items.nth(3)).toBeFocused();
	await page.keyboard.press('ArrowUp');
	await expect(items.first()).toBeFocused();
	await page.keyboard.press('Escape');

	await editor.evaluate((element) => {
		if (!('wordDesignPreferences' in element)) throw new Error('Missing Word preferences');
		let schemes = [{ kind: 'fonts', name: 'Reading', majorFont: 'Georgia', minorFont: 'Verdana' }];
		element.wordDesignPreferences = {
			read: () => undefined,
			write: () => {},
			schemes: {
				read: () => schemes,
				write: (value: typeof schemes) => {
					schemes = value;
				},
			},
		};
	});
	const fonts = editor.getByRole('button', { name: 'Fonts', exact: true });
	await fonts.click();
	const custom = editor.getByRole('group', { name: 'Custom', exact: true });
	await expect(custom.getByRole('menuitemradio', { name: 'Reading', exact: true })).toBeVisible();
	await expect(custom.getByRole('menuitem')).toHaveCount(0);
	await editor
		.getByRole('group', { name: 'Manage custom schemes' })
		.getByRole('menuitem', { name: 'Edit Reading' })
		.click();
	const edit = dialogByHeading(editor, 'Customize Fonts');
	await expect(edit.getByText('Heading font', { exact: true })).toBeVisible();
	await edit.getByRole('button', { name: 'Delete', exact: true }).click();
	const confirm = dialogByHeading(editor, 'Delete custom scheme');
	await expect(confirm).toContainText('Reading');
	await confirm.getByRole('button', { name: 'Cancel', exact: true }).click();
	await expect(edit.getByRole('button', { name: 'Delete', exact: true })).toBeFocused();
	await edit.getByRole('button', { name: 'Delete', exact: true }).click();
	await confirm.getByRole('button', { name: 'Delete', exact: true }).click();
	await expect(fonts).toBeFocused();
	await fonts.click();
	await expect(custom).toHaveCount(0);
});

test('Word exports an edited theme and imports it into a new document', async ({ page }) => {
	await page.goto('/?framework=vanilla');
	await demoReady(page);
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const button = (name: string) => editor.getByRole('button', { name, exact: true });
	await editor.getByRole('tab', { name: 'Design', exact: true }).click();
	await button('Themes').click();
	await editor.getByRole('menuitemradio', { name: 'Wisp', exact: true }).click();
	await editor.evaluate((element) => {
		if (
			!('documentModel' in element) ||
			!element.documentModel ||
			typeof element.documentModel !== 'object'
		)
			throw new Error('Missing Word document model');
		element.documentModel = {
			...element.documentModel,
			blocks: [
				{
					type: 'paragraph',
					id: 'reflection',
					runs: [
						{
							text: '',
							image: {
								relId: '',
								partName: '',
								contentType: 'application/octet-stream',
								widthPx: 120,
								heightPx: 60,
								shape: { preset: 'rect', effectRef: { index: 3 } },
							},
						},
					],
				},
			],
		};
	});
	await button('Effects').click();
	const texture = editor.getByRole('menuitemradio', { name: 'Grunge Texture', exact: true });
	await expect(texture).toBeDisabled();
	await expect(texture).toHaveAccessibleDescription(
		'This effect requires picture fills for shapes.',
	);
	await editor.getByRole('menuitemradio', { name: 'Reflection', exact: true }).click();
	await expect(editor.locator('.dve-shape-drawing svg g[mask] path')).toBeVisible();
	await button('Effects').click();
	await editor.getByRole('menuitemradio', { name: 'Glow Edge', exact: true }).click();
	await button('Themes').click();
	await editor.getByRole('menuitem', { name: 'Save Current Theme', exact: true }).click();
	const dialog = editor.locator('office-ui-dialog.dve-design-dialog');
	await dialog.getByRole('textbox', { name: 'Name', exact: true }).fill('Research');
	const download = page.waitForEvent('download');
	await dialog.getByRole('button', { name: 'Save', exact: true }).click();
	const saved = await download;
	expect(saved.suggestedFilename()).toBe('Research.thmx');
	const path = await saved.path();
	if (!path) throw new Error('Saved theme has no download path');
	const bytes = await readFile(path);
	const zip = await JSZip.loadAsync(bytes);
	const part = await zip.file('theme/theme/theme1.xml')?.async('string');
	expect(part).toContain('name="Glow Edge"');
	expect(part).toContain('<a:gradFill');
	expect(part).toContain('<a:lnStyleLst');
	if (!part) throw new Error('Missing theme XML');
	zip.file(
		'theme/theme/theme1.xml',
		part.replace(
			/<a:bgFillStyleLst[^>]*><a:solidFill[^>]*>.*?<\/a:solidFill>/u,
			'<a:bgFillStyleLst><a:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId2"/></a:blipFill>',
		),
	);
	const pictureTheme = await zip.generateAsync({ type: 'nodebuffer' });
	await newDocument(page);
	await editor
		.locator('office-ui-message-dialog')
		.getByRole('button', { name: 'Discard', exact: true })
		.click();
	await editor.getByRole('tab', { name: 'Design', exact: true }).click();
	await button('Themes').click();
	const chooser = page.waitForEvent('filechooser');
	await editor.getByRole('menuitem', { name: 'Browse for Themes', exact: true }).click();
	await (
		await chooser
	).setFiles({
		name: 'Research.thmx',
		mimeType: 'application/vnd.ms-officetheme',
		buffer: pictureTheme,
	});
	const warning = editor.getByRole('alertdialog', { name: 'Theme picture fills replaced' });
	await expect(warning).toContainText('The theme uses solid colors in place of picture fills.');
	await warning.getByRole('button', { name: 'OK', exact: true }).click();
	await expect
		.poll(() =>
			editor.evaluate((element) => {
				if ('documentModel' in element && typeof element.documentModel === 'object')
					return JSON.stringify(element.documentModel);
			}),
		)
		.toContain('Research');
	await button('Effects').click();
	await expect(
		editor.getByRole('menuitemradio', { name: 'Glow Edge', exact: true }),
	).toHaveAttribute('aria-checked', 'true');
});
