import { expect, test, type Page } from '@playwright/test';
import {
	embeddedCells,
	lastOpenedFile,
	openedFiles,
	storeEdit,
	takeEmbeddedFiles,
	withFirstCell,
} from '../embedded-files';
import { clickRibbonControl, editor, FRAMEWORKS, newWorkbook, startSharing } from './helpers';

test.use({ viewport: { width: 1600, height: 900 } });

const cells = async (page: Page) =>
	embeddedCells(
		await editor(page).evaluate(async (node) =>
			Array.from(await (node as HTMLElement & { saveBytes(): Promise<Uint8Array> }).saveBytes()),
		),
	);

async function insertWorksheet(page: Page) {
	const host = editor(page);
	await host.getByRole('tab', { name: 'Insert', exact: true }).click();
	// Its group is folded where the ribbon has no room for it.
	await clickRibbonControl(
		page,
		host.getByRole('button', { name: 'Object', exact: true, includeHidden: true }),
	);
	const dialog = host.locator('office-ui-dialog[open]');
	await dialog.getByLabel('Object type').selectOption({ label: 'Excel Worksheet' });
	await dialog.getByRole('button', { name: 'Insert', exact: true }).click();
}

test('a collaborator can copy the worksheet while its owner edits the original', async ({
	context,
}) => {
	await context.grantPermissions(['clipboard-read', 'clipboard-write']);
	await context.addInitScript(takeEmbeddedFiles);
	const room = `objects-${Date.now().toString(36)}`;
	const ada = await context.newPage();
	await newWorkbook(ada, 'vanilla');
	await startSharing(ada, 'Ada', room);
	const bob = await context.newPage();
	await newWorkbook(bob, 'react');
	await startSharing(bob, 'Bob', room);

	await ada.bringToFront();
	await insertWorksheet(ada);
	await expect.poll(() => ada.evaluate(openedFiles)).toHaveLength(1);
	const original = await ada.evaluate(lastOpenedFile);
	await ada.evaluate(storeEdit, await withFirstCell(original, 'Source'));
	await expect.poll(() => cells(bob)).toEqual(['Source']);
	await bob.bringToFront();
	const picture = editor(bob).getByRole('img', { name: 'Excel Worksheet' });
	await picture.click({ force: true });
	await bob.keyboard.press('Control+c');
	await bob.keyboard.press('Control+v');
	await expect(picture).toHaveCount(2);
	await expect.poll(() => cells(ada)).toEqual(['Source', 'Source']);
	await ada.evaluate(storeEdit, await withFirstCell(original, 'Edited'));
	await expect.poll(async () => (await cells(bob)).sort()).toEqual(['Edited', 'Source']);
	await bob.keyboard.press('Control+z');
	await expect.poll(() => cells(ada)).toEqual(['Edited']);
	await bob.keyboard.press('Control+y');
	await expect.poll(async () => (await cells(ada)).sort()).toEqual(['Edited', 'Source']);
	expect(await bob.evaluate(openedFiles)).toEqual([]);
});

for (const framework of FRAMEWORKS) {
	test(`${framework}: creates, edits and copies an embedded worksheet in separate undo steps`, async ({
		page,
	}) => {
		await page.context().grantPermissions(['clipboard-read', 'clipboard-write']);
		await page.addInitScript(takeEmbeddedFiles);
		await newWorkbook(page, framework);
		const host = editor(page);
		await insertWorksheet(page);
		// The new object opens at once.
		const opened = [{ fileName: 'Excel Worksheet.xlsx', editable: true }];
		await expect.poll(() => page.evaluate(openedFiles)).toEqual(opened);
		const picture = host.getByRole('img', { name: 'Excel Worksheet' });
		await expect(picture).toBeVisible();
		expect(await cells(page)).toEqual(['']);

		const empty = await page.evaluate(lastOpenedFile);
		await page.evaluate(storeEdit, await withFirstCell(empty, 'Hello'));
		await expect(picture).toBeVisible();
		expect(await cells(page)).toEqual(['Hello']);
		await host.getByRole('button', { name: /^Undo/u }).first().click();
		await expect.poll(() => cells(page)).toEqual(['']);
		await host.getByRole('button', { name: /^Redo/u }).first().click();
		await expect.poll(() => cells(page)).toEqual(['Hello']);

		await picture.dblclick({ force: true });
		await expect.poll(() => page.evaluate(openedFiles)).toEqual([...opened, ...opened]);

		// A copy has its own package, even while the host is editing the original.
		await page.keyboard.press('Control+c');
		await page.keyboard.press('Control+v');
		await expect(picture).toHaveCount(2);
		await expect.poll(() => cells(page)).toEqual(['Hello', 'Hello']);
		expect(await page.evaluate(openedFiles)).toEqual([...opened, ...opened]);
		await page.evaluate(storeEdit, await withFirstCell(empty, 'Original'));
		await expect.poll(async () => (await cells(page)).sort()).toEqual(['Hello', 'Original']);
		await host.getByRole('button', { name: /^Undo/u }).first().click();
		await expect.poll(() => cells(page)).toEqual(['Hello', 'Hello']);
		await host.getByRole('button', { name: /^Undo/u }).first().click();
		await expect.poll(() => cells(page)).toEqual(['Hello']);
		await host.getByRole('button', { name: /^Redo/u }).first().click();
		await expect.poll(() => cells(page)).toEqual(['Hello', 'Hello']);
	});
}

test('a worksheet that was cut moves to another workbook on the page', async ({ page }) => {
	await page.context().grantPermissions(['clipboard-read', 'clipboard-write']);
	await page.addInitScript(takeEmbeddedFiles);
	await newWorkbook(page, 'vanilla');
	await insertWorksheet(page);
	await expect.poll(() => page.evaluate(openedFiles)).toHaveLength(1);
	const empty = await page.evaluate(lastOpenedFile);
	await page.evaluate(storeEdit, await withFirstCell(empty, 'Moved'));
	const first = editor(page).first();
	const picture = first.getByRole('img', { name: 'Excel Worksheet' });
	await picture.click({ force: true });
	await page.keyboard.press('Control+x');
	await expect(picture).toHaveCount(0);

	// The suite keeps an editor for each open workbook in one page.
	await page.evaluate(() => {
		const other = document.createElement('xlsx-editor') as HTMLElement & {
			newWorkbook(): void;
			focusGrid(): void;
		};
		other.id = 'other';
		other.style.cssText = 'position: fixed; inset: 0; z-index: 9999; display: block';
		document.body.append(other);
		other.newWorkbook();
		other.focusGrid();
	});
	const other = page.locator('#other');
	const moved = other.getByRole('img', { name: 'Excel Worksheet' });
	await expect(other.locator('[part="grid"]')).toBeVisible();
	await page.keyboard.press('Control+v');
	await expect(moved).toHaveCount(1);
	const saved = () =>
		other.evaluate(async (node) =>
			Array.from(await (node as HTMLElement & { saveBytes(): Promise<Uint8Array> }).saveBytes()),
		);
	expect(await embeddedCells(await saved())).toEqual(['Moved']);

	// Paste Special has the object and its preview, and none of the choices for cells.
	await page.keyboard.press('Control+Alt+v');
	const dialog = other.locator('office-ui-dialog[open]');
	await expect(dialog.getByRole('radio')).toHaveCount(2);
	await dialog.getByRole('radio', { name: 'Picture', exact: true }).check();
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	await expect(moved).toHaveCount(2);
	expect(await embeddedCells(await saved())).toEqual(['Moved']);
	await page.keyboard.press('Control+z');
	await page.keyboard.press('Control+z');
	await expect(moved).toHaveCount(0);
});
