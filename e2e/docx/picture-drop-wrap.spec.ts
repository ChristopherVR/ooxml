import { expect, test, type Locator, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { newDocument } from './helpers';

/** A 40x20 PNG drawn by the browser, as the bytes a dropped file would carry. */
async function pngBase64(page: Page): Promise<string> {
	return page.evaluate(() => {
		const canvas = document.createElement('canvas');
		canvas.width = 40;
		canvas.height = 20;
		canvas.getContext('2d')!.fillRect(0, 0, 40, 20);
		return canvas.toDataURL('image/png').split(',')[1]!;
	});
}

async function savedXml(editor: Locator): Promise<string> {
	return (await JSZip.loadAsync(await savedBytes(editor)))
		.file('word/document.xml')!
		.async('string');
}

async function savedBytes(editor: Locator): Promise<Buffer> {
	return Buffer.from(
		await editor.evaluate(async (node) =>
			Array.from(await (node as unknown as { saveBytes(): Promise<Uint8Array> }).saveBytes()),
		),
	);
}

/** Drops `name` (a PNG) on the canvas at a viewport point, as a file dragged from the desktop. */
async function dropPicture(editor: Locator, data: string, x: number, y: number, name = 'dot.png') {
	await editor.evaluate(
		(node, { data, x, y, name }) => {
			const bytes = Uint8Array.from(atob(data), (char) => char.charCodeAt(0));
			const transfer = new DataTransfer();
			transfer.items.add(new File([bytes], name, { type: 'image/png' }));
			const canvas = node.shadowRoot!.querySelector('.dve-canvas')!;
			const init = {
				dataTransfer: transfer,
				clientX: x,
				clientY: y,
				bubbles: true,
				composed: true,
			};
			const target = node.shadowRoot!.elementFromPoint(x, y) ?? canvas;
			target.dispatchEvent(new DragEvent('dragover', { ...init, cancelable: true }));
			target.dispatchEvent(new DragEvent('drop', { ...init, cancelable: true }));
		},
		{ data, x, y, name },
	);
}

async function documentWithPicture(page: Page, framework = 'vanilla') {
	await page.goto(`/?framework=${framework}`);
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const surface = editor.locator('.ProseMirror');
	await surface.click();
	await page.keyboard.type('Before after');
	const data = await pngBase64(page);
	const line = editor.getByText('Before after').last();
	const box = (await line.boundingBox())!;
	// Between "Before" and " after": about half of the text's width.
	await dropPicture(editor, data, box.x + box.width * 0.5, box.y + box.height / 2);
	await expect(surface.locator('img[data-docx-image]')).toHaveCount(1);
	return { editor, surface };
}

test('a picture file dropped on the page is inserted there as an inline picture', async ({
	page,
}) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	const { editor, surface } = await documentWithPicture(page);
	await expect(surface.locator('img[data-docx-image]')).toHaveAttribute('alt', 'dot');
	const text = await surface
		.locator('p')
		.first()
		.evaluate((p) => {
			const parts: string[] = [];
			const walk = (node: Node) => {
				if (node instanceof HTMLImageElement) parts.push('[picture]');
				else if (node.nodeType === Node.TEXT_NODE) parts.push(node.textContent ?? '');
				else node.childNodes.forEach(walk);
			};
			walk(p);
			return parts.join('');
		});
	// Dropped between the words, not appended at the end.
	expect(text).toMatch(/^Bef.*\[picture\].*after$/);
	expect(text.replace('[picture]', '')).toBe('Before after');
	const xml = await savedXml(editor);
	expect(xml).toContain('<wp:inline');
	expect(xml).toContain('descr="dot"');
	expect(errors).toEqual([]);
});

test('in Print Layout a dropped picture lands at the drop point and can be selected', async ({
	page,
}) => {
	await page.goto('/');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	await editor.locator('.ProseMirror').click();
	await page.keyboard.type('Before after');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	// The line spans the column; the text fragment is just the words.
	const line = editor.locator('.dve-print-line', { hasText: 'Before after' }).first();
	const box = (await line.locator('[data-source-start]').first().boundingBox())!;
	await dropPicture(editor, await pngBase64(page), box.x + box.width * 0.5, box.y + box.height / 2);
	await expect(editor.locator('.dve-print-page .dve-print-picture')).toHaveCount(1);
	const xml = await savedXml(editor);
	const body = xml.replace(/<w:rPr>.*?<\/w:rPr>/g, '');
	expect(body).not.toMatch(/after<\/w:t><\/w:r><w:r><w:drawing>/);
	expect(body).toMatch(/<w:t[^>]*>Bef[^<]*<\/w:t><\/w:r><w:r><w:drawing>/);
	await editor.locator('.dve-print-page .dve-print-picture').click();
	await expect(editor.getByRole('tab', { name: 'Picture Format', exact: true })).toBeVisible();
});

test.describe('Picture Format on a wide window', () => {
	// Wide enough that Picture Format keeps Arrange (Wrap Text) and Size (Crop, Format) unfolded.
	test.use({ viewport: { width: 2100, height: 950 } });
	test('Picture Format wraps and crops the picture, and the menu offers Wrap Text', async ({
		page,
	}) => {
		const { editor, surface } = await documentWithPicture(page);
		await surface.locator('img[data-docx-image]').click();
		const tab = editor.getByRole('tab', { name: 'Picture Format', exact: true });
		await expect(tab).toBeVisible();
		await tab.click();
		const panel = editor.locator('[data-ribbon-tab="picture-format"]');
		await panel.getByRole('combobox', { name: 'Wrap text' }).selectOption('square');
		expect(await savedXml(editor)).toContain('<wp:wrapSquare wrapText="bothSides"/>');

		await surface.locator('.dve-picture img').first().click({ button: 'right' });
		const menu = editor.locator('office-ui-context-menu');
		await expect(menu.getByRole('menuitemcheckbox', { name: 'Square' })).toHaveAttribute(
			'aria-checked',
			'true',
		);
		await menu.getByRole('menuitemcheckbox', { name: 'Top and Bottom' }).click();
		expect(await savedXml(editor)).toContain('<wp:wrapTopAndBottom/>');

		await surface.locator('.dve-picture img').first().click();
		await panel.getByRole('button', { name: 'Format picture', exact: true }).click();
		const dialog = editor.locator('.dve-picture-dialog');
		await dialog.locator('.dve-picture-crop').getByLabel('Left').fill('25');
		await expect(dialog.getByLabel('Width')).toHaveValue('30');
		await dialog.getByRole('button', { name: 'OK' }).click();
		const xml = await savedXml(editor);
		expect(xml).toContain('<a:srcRect l="25000"/>');
		expect(xml).toMatch(/<wp:extent cx="285750" cy="190500"\/>/);

		// Crop shows Word's crop handles; dragging the bottom one up and pressing Enter crops it. A
		// cropped picture is painted in its SVG frame.
		await surface.locator('.dve-picture').first().click();
		await panel.getByRole('button', { name: 'Crop', exact: true }).click();
		const bottom = editor.locator('.dve-crop-overlay .dve-crop-b');
		await expect(bottom).toBeVisible();
		const handle = (await bottom.boundingBox())!;
		await page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2);
		await page.mouse.down();
		await page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2 - 10, {
			steps: 4,
		});
		await page.mouse.up();
		await page.keyboard.press('Enter');
		await expect(editor.locator('.dve-crop-overlay')).toHaveCount(0);
		expect(await savedXml(editor)).toMatch(/<a:srcRect l="25000" b="\d+"\/>/);
	});

	test('on a Print Layout page a right click opens the picture menu and Crop shows its handles', async ({
		page,
	}) => {
		const { editor } = await documentWithPicture(page);
		await editor.getByRole('tab', { name: 'View', exact: true }).click();
		await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
		await editor.getByRole('combobox', { name: 'Zoom', exact: true }).selectOption('150');
		const picture = editor.locator('.dve-print-page .dve-print-picture');
		const menu = editor.locator('office-ui-context-menu');
		const wrapTo = async (name: string) => {
			await picture.click({ button: 'right' });
			await menu.getByRole('menuitemcheckbox', { name, exact: true }).click();
		};
		await wrapTo('Square');
		await expect(editor.locator('.dve-print-page .dve-print-float')).toHaveCount(1);
		expect(await savedXml(editor)).toContain('<wp:wrapSquare wrapText="bothSides"/>');
		// The floating picture: the caret goes away from it first.
		await page.keyboard.press('Escape');
		await picture.click({ button: 'right' });
		await expect(
			menu.getByRole('menuitemcheckbox', { name: 'Square', exact: true }),
		).toHaveAttribute('aria-checked', 'true');
		await page.keyboard.press('Escape');

		await editor.getByRole('tab', { name: 'Picture Format', exact: true }).click();
		const panel = editor.locator('[data-ribbon-tab="picture-format"]');
		await panel.getByRole('button', { name: 'Crop', exact: true }).click();
		const overlay = editor.locator('.dve-crop-overlay');
		const [frame, drawn] = [(await overlay.boundingBox())!, (await picture.boundingBox())!];
		expect(drawn.width).toBeCloseTo(60, 0);
		for (const side of ['x', 'y', 'width', 'height'] as const)
			expect(Math.abs(frame[side] - drawn[side])).toBeLessThan(1);
		await expect(editor.locator('.dve-print-float-frame')).toBeHidden();
		const handle = (await overlay.locator('.dve-crop-r').boundingBox())!;
		const [x, y] = [handle.x + handle.width / 2, handle.y + handle.height / 2];
		await page.mouse.move(x, y);
		await page.mouse.down();
		await page.mouse.move(x - 15, y, { steps: 4 });
		await page.mouse.up();
		await page.keyboard.press('Enter');
		await expect(overlay).toHaveCount(0);
		// 15 of the 60 pixels that the picture has at this zoom.
		expect(await savedXml(editor)).toMatch(/<a:srcRect r="25000"\/>/);
		await expect(editor.locator('.dve-print-float-frame')).toBeVisible();
	});
});

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: Picture Format previews styles and saves photo adjustments, size and borders`, async ({
		page,
	}) => {
		await page.setViewportSize({ width: 1920, height: 950 });
		const errors: string[] = [];
		page.on('pageerror', (error) => errors.push(error.message));
		const { editor, surface } = await documentWithPicture(page, framework);
		await surface.locator('img[data-docx-image]').click();
		const panel = editor.locator('[data-ribbon-tab="picture-format"]');
		const menu = (name: string) => panel.getByRole('combobox', { name, exact: true });
		const width = panel.getByRole('spinbutton', { name: 'Picture width (inches)', exact: true });
		await width.fill('3');
		await width.press('Tab');
		await expect(panel.getByRole('spinbutton', { name: 'Picture height (inches)' })).toHaveValue(
			'1.5',
		);
		await menu('Picture Styles').press('Enter');
		const gallery = editor.getByRole('menu', { name: 'Picture Styles' });
		await expect(gallery.getByRole('menuitemradio')).toHaveCount(28);
		await expect(gallery.locator('svg')).toHaveCount(28);
		const rect = (await gallery.boundingBox())!;
		const group = (await panel.getByRole('group', { name: 'Arrange controls' }).boundingBox())!;
		if (framework === 'vanilla')
			await page.screenshot({
				path: 'test-results/word-picture-format.png',
				clip: { x: 0, y: 40, width: group.x + group.width, height: rect.y + rect.height - 15 },
			});
		await page.keyboard.press('ArrowRight');
		await expect(
			gallery.getByRole('menuitemradio', { name: 'Beveled Matte, White' }),
		).toBeFocused();
		await gallery.getByRole('menuitemradio', { name: 'Metal Oval' }).click();
		await expect(surface.locator('.dve-picture svg').first()).toBeVisible();
		expect(await savedXml(editor)).toContain('prst="ellipse"');
		await page.keyboard.press('Control+z');
		expect(await savedXml(editor)).not.toContain('prst="ellipse"');
		await expect(width).toHaveValue('3');
		await menu('Picture Styles').press('Enter');
		await gallery.getByRole('menuitemradio', { name: 'Drop Shadow Rectangle' }).click();
		await panel.getByRole('button', { name: 'Picture Border', exact: true }).click();
		await menu('Picture border weight').selectOption('3');
		await menu('Picture Effects').selectOption('glow');
		await menu('Corrections').selectOption({ label: 'Brightness +20%, Contrast -20%' });
		await menu('Color').selectOption('grayscale');
		await menu('Transparency').selectOption('30');
		const bytes = await savedBytes(editor);
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		expect(xml).toContain('cx="2743200" cy="1371600"');
		expect(xml).toContain('w="38100"');
		expect(xml).toContain('<a:outerShdw');
		expect(xml).toContain('<a:glow');
		expect(xml).toContain('<a:grayscl');
		expect(xml).toContain('bright="20000" contrast="-20000"');
		expect(xml).toContain('amt="70000"');
		await editor.evaluate(async (node, data) => {
			await (node as unknown as { load(data: Uint8Array): Promise<void> }).load(
				Uint8Array.from(data),
			);
		}, Array.from(bytes));
		await expect(surface.locator('.dve-picture svg').first()).toBeVisible();
		await surface.locator('.dve-picture').first().click();
		await panel.getByRole('button', { name: 'Reset Picture', exact: true }).click();
		const clear = await savedXml(editor);
		expect(clear).not.toMatch(/<a:(?:outerShdw|glow|grayscl|lum|alphaModFix|ln)\b/u);
		expect(clear).toContain('cx="2743200" cy="1371600"');
		expect(errors).toEqual([]);
	});
