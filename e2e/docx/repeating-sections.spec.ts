// Repeating section and picture content controls: inserted from the ribbon, items added with the
// plus button and the context menu, the picture chosen by a click in each layout.
import { expect, test, type Locator, type Page } from '@playwright/test';
import { savedDocument } from './saved-document';
import { newDocument, reveal } from './helpers';

const PNG = Buffer.from(
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
	'base64',
);
const body = (editor: Locator) => editor.locator('.ProseMirror');
const plus = (editor: Locator) =>
	editor.getByRole('button', { name: 'Insert Item After', exact: true });

async function start(page: Page) {
	await page.setViewportSize({ width: 1700, height: 900 });
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	await body(editor).click();
	return editor;
}
async function setView(editor: Locator, mode: string) {
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	const select = editor.getByRole('combobox', { name: 'Layout view' });
	await reveal(editor, select);
	await select.selectOption(mode);
}
async function insertControl(editor: Locator, value: string) {
	await editor.getByRole('tab', { name: 'Insert', exact: true }).click();
	const select = editor.getByRole('combobox', { name: 'Content control', exact: true });
	await reveal(editor, select);
	await select.selectOption(value);
}

test('a repeating section is inserted, repeated, undone and reduced to its last item', async ({
	page,
}) => {
	const editor = await start(page);
	await page.keyboard.type('Guest: ');
	await insertControl(editor, 'text');
	await page.keyboard.type('Ada');
	await insertControl(editor, 'repeatingSection');
	const paragraphs = body(editor).locator('p');
	await expect(plus(editor)).toBeVisible();
	await plus(editor).click();
	await expect(paragraphs).toHaveText(['Guest: Ada', 'Guest: Click or tap here to enter text.']);
	// One undo step takes the whole item away, and redo brings it back.
	await page.keyboard.press('Control+z');
	await expect(paragraphs).toHaveText(['Guest: Ada']);
	await page.keyboard.press('Control+y');
	await expect(paragraphs).toHaveCount(2);
	await paragraphs.nth(1).locator('.dve-sdt').click();
	await page.keyboard.type('Bob');
	await expect(paragraphs.nth(1)).toHaveText('Guest: Bob');

	await paragraphs.nth(1).click({ button: 'right' });
	await editor.getByRole('menuitem', { name: 'Insert Item Before', exact: true }).click();
	await expect(paragraphs).toHaveCount(3);
	const { xml } = await savedDocument(page, 'ui-repeating-section.docx');
	expect(xml.match(/<w15:repeatingSection\/>/g)).toHaveLength(1);
	expect(xml.match(/<w15:repeatingSectionItem\/>/g)).toHaveLength(3);
	const ids = [...xml.matchAll(/<w:sdtPr>\s*<w:id w:val="(-?\d+)"/g)].map((match) => match[1]);
	expect(new Set(ids).size).toBe(7);

	for (const left of [2, 1]) {
		await paragraphs.first().click({ button: 'right' });
		await editor.getByRole('menuitem', { name: 'Delete Item', exact: true }).click();
		await expect(paragraphs).toHaveCount(left);
	}
	await paragraphs.first().click({ button: 'right' });
	await expect(editor.getByRole('menuitem', { name: 'Delete Item', exact: true })).toHaveAttribute(
		'aria-disabled',
		'true',
	);
});

test('the plus button stays out of Print Layout and Read Mode', async ({ page }) => {
	const editor = await start(page);
	await page.keyboard.type('Item');
	await insertControl(editor, 'repeatingSection');
	await expect(plus(editor)).toBeVisible();
	for (const mode of ['print', 'read']) {
		await setView(editor, mode);
		await expect(plus(editor)).toBeHidden();
	}
});

test('the plus button is neither printed nor in a PDF of the page', async ({ page }) => {
	const editor = await start(page);
	await page.keyboard.type('Item');
	await insertControl(editor, 'repeatingSection');
	await expect(plus(editor)).toBeVisible();
	await page.emulateMedia({ media: 'print' });
	await expect(plus(editor)).toBeHidden();
	// The browser's own print (Ctrl+P, Save as PDF) draws the print styles, as page.pdf does.
	const drawn = await editor.locator('.dve-repeating-add').evaluate((button) => {
		const { width, height } = button.getBoundingClientRect();
		return { width, height, display: getComputedStyle(button).display };
	});
	expect(drawn).toEqual({ width: 0, height: 0, display: 'none' });
	await page.emulateMedia({ media: 'screen' });
	await expect(plus(editor)).toBeVisible();
});

test('the items are reached with the keyboard alone', async ({ page }) => {
	const editor = await start(page);
	await page.keyboard.type('Item');
	await insertControl(editor, 'repeatingSection');
	await expect(plus(editor)).toBeVisible();
	await body(editor).focus();
	await page.keyboard.press('Shift+F10');
	const after = editor.getByRole('menuitem', { name: 'Insert Item After', exact: true });
	await expect(after).toBeVisible();
	for (let key = 0; key < 40; key++) {
		if (await after.evaluate((entry) => entry.matches(':focus'))) break;
		await page.keyboard.press('ArrowDown');
	}
	await expect(after).toBeFocused();
	await page.keyboard.press('Enter');
	await expect(body(editor).locator('p')).toHaveText(['Item', 'Item']);
});

test('the plus button stands at the end of right-to-left text in a right-to-left page', async ({
	page,
}) => {
	const editor = await start(page);
	await page.evaluate(() => (document.documentElement.dir = 'rtl'));
	await page.keyboard.type('\u05e9\u05dc\u05d5\u05dd');
	await editor.getByRole('tab', { name: 'Review', exact: true }).click();
	const direction = editor.getByLabel('Paragraph direction', { exact: true });
	await reveal(editor, direction);
	await direction.selectOption('rtl');
	await insertControl(editor, 'repeatingSection');
	await expect(plus(editor)).toBeVisible();
	const text = await body(editor)
		.locator('p')
		.first()
		.evaluate((paragraph) => {
			const range = paragraph.ownerDocument.createRange();
			range.selectNodeContents(paragraph);
			return range.getBoundingClientRect().left;
		});
	const button = (await plus(editor).boundingBox())!;
	expect(button.x + button.width).toBeLessThanOrEqual(text);
	expect(text - button.x - button.width).toBeLessThan(16);
	await plus(editor).click();
	await expect(body(editor).locator('p')).toHaveCount(2);
});

test('a picture control keeps its control and its prompt when it is resized', async ({ page }) => {
	const editor = await start(page);
	await insertControl(editor, 'picture');
	const picture = editor.locator('.ProseMirror .dve-picture').first();
	const before = (await picture.boundingBox())!;
	let asked = false;
	page.on('filechooser', () => (asked = true));
	const handle = (await picture.locator('.dve-picture-handle').boundingBox())!;
	const [x, y] = [handle.x + handle.width / 2, handle.y + handle.height / 2];
	await page.mouse.move(x, y);
	await page.mouse.down();
	await page.mouse.move(x - 60, y - 60, { steps: 4 });
	await page.mouse.up();
	await expect
		.poll(async () => (await picture.boundingBox())!.width)
		.toBeLessThan(before.width - 30);
	await page.waitForTimeout(300);
	expect(asked).toBe(false);
	const { xml } = await savedDocument(page, 'ui-picture-control-resized.docx');
	expect(xml).toMatch(/<w:showingPlcHdr\/>\s*<w:picture\/>/);
	const [, cx, cy] = /<wp:extent cx="(\d+)" cy="(\d+)"/.exec(xml)!;
	expect(Number(cx)).toBeLessThan(1_700_000);
	expect(cx).toBe(cy);
});

for (const print of [false, true])
	test(`a click on an empty picture control chooses its picture${print ? ' in Print Layout' : ''}`, async ({
		page,
	}) => {
		const editor = await start(page);
		await insertControl(editor, 'picture');
		// Its code loads on first use.
		await expect(editor.locator('.ProseMirror .dve-picture')).toBeVisible();
		if (print) await setView(editor, 'print');
		const empty = await savedDocument(page, 'ui-picture-control-empty.docx');
		expect(empty.xml).toMatch(/<w:showingPlcHdr\/>\s*<w:picture\/>/);
		const picture = editor.locator(print ? '.dve-print-picture' : '.ProseMirror .dve-picture');
		const choosing = page.waitForEvent('filechooser');
		await picture.first().click();
		await (await choosing).setFiles({ name: 'me.png', mimeType: 'image/png', buffer: PNG });
		await expect
			.poll(async () => (await savedDocument(page, 'ui-picture-control.docx')).xml)
			.not.toContain('showingPlcHdr');
		const { xml } = await savedDocument(page, 'ui-picture-control.docx');
		expect(xml).toContain('<w:picture/>');
		expect(xml.match(/<w:drawing>/g)).toHaveLength(1);
		// A filled control only selects its picture.
		let opened = false;
		page.on('filechooser', () => (opened = true));
		await picture.first().click();
		await page.waitForTimeout(300);
		expect(opened).toBe(false);
	});
