import { isDeepStrictEqual } from 'node:util';
import { readFile } from 'node:fs/promises';
import { expect, test, type Locator, type Page } from '@playwright/test';
import type { Table } from '../../src/core/docx/model';
import JSZip from 'jszip';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import {
	clickInEditor,
	dialogByHeading,
	insertTableOfSize,
	newDocument,
	reveal,
	saveButton,
} from './helpers';

const SPACING = '<w:tblCellSpacing w:w="72" w:type="dxa"/>';

async function openProperties(editor: Locator): Promise<Locator> {
	await editor.getByRole('tab', { name: 'Table Layout', exact: true }).click();
	const properties = editor.getByRole('button', { name: 'Table properties', exact: true });
	await reveal(editor, properties);
	await properties.click();
	return dialogByHeading(editor, 'Table properties');
}

/** Turns the spacing of the table at the cursor on with a gap, or off. */
async function setSpacing(editor: Locator, inches: string | undefined) {
	const dialog = await openProperties(editor);
	const allow = dialog.getByRole('checkbox', { name: 'Allow spacing between cells', exact: true });
	await allow.setChecked(inches !== undefined);
	const gap = dialog.getByRole('spinbutton', { name: 'Spacing between cells (inches)' });
	if (inches !== undefined) await gap.fill(inches);
	else await expect(gap).toBeDisabled();
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	await expect(dialog).toBeHidden();
}

async function savedXml(page: Page): Promise<string> {
	const downloading = page.waitForEvent('download');
	await saveButton(page).click();
	const zip = await JSZip.loadAsync(await readFile((await (await downloading).path())!));
	return zip.file('word/document.xml')!.async('string');
}

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: Table Properties sets, draws, undoes and saves cell spacing`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		await insertTableOfSize(page, 2, 3);
		const editor = page.locator('docx-editor');
		const table = editor.locator('.ProseMirror table').first();
		await clickInEditor(table.locator('td').first().locator('p'));
		await setSpacing(editor, '0.1');
		await expect(table).toHaveCSS('border-collapse', 'separate');
		// 0.1 inch is 9.6 px, which Chrome rounds to a 64th.
		await expect(table).toHaveCSS('border-spacing', /^9\.(59|6)/);

		await editor.getByRole('button', { name: 'Print Layout', exact: true }).first().click();
		const cells = editor.locator('.dve-print-cell');
		await expect(cells.first()).toBeVisible();
		const [first, second, below] = await Promise.all(
			[0, 1, 3].map((index) => cells.nth(index).boundingBox()),
		);
		expect(second!.x - first!.x - first!.width).toBeCloseTo(9.6, 0);
		expect(below!.y - first!.y - first!.height).toBeCloseTo(9.6, 0);

		// A click in the gap goes to the nearest cell.
		await page.mouse.click(second!.x - 2, second!.y + second!.height / 2);
		await page.keyboard.type('near');
		await expect(table.locator('td').nth(1)).toHaveText('near');
		await page.keyboard.press('Control+z');

		const xml = await savedXml(page);
		// On the table and on each of its two rows, as Word writes it.
		expect(xml.split(SPACING)).toHaveLength(4);

		await page.keyboard.press('Control+z');
		await expect(table).toHaveCSS('border-collapse', 'collapse');
		await page.keyboard.press('Control+y');
		await expect(table).toHaveCSS('border-collapse', 'separate');
		await setSpacing(editor, undefined);
		await expect(table).toHaveCSS('border-collapse', 'collapse');
		expect(await savedXml(page)).not.toContain('tblCellSpacing');
	});
}

test('the editing view keeps clicks in a gap and new columns inside the table', async ({
	page,
}) => {
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	await insertTableOfSize(page, 2, 3);
	const editor = page.locator('docx-editor');
	const table = editor.locator('.ProseMirror table').first();
	await clickInEditor(table.locator('td').first().locator('p'));
	await setSpacing(editor, '0.2');
	const [first, second] = await Promise.all(
		[3, 4].map((index) => table.locator('td').nth(index).boundingBox()),
	);
	expect(second!.x - first!.x - first!.width).toBeGreaterThan(15);
	await page.mouse.click(second!.x - 4, second!.y + second!.height / 2);
	await page.keyboard.type('near');
	await expect(table.locator('td').nth(4)).toHaveText('near');

	await editor.getByRole('button', { name: 'Insert column right', exact: true }).click();
	await expect(table.locator('tr').first().locator('td')).toHaveCount(4);
	const [whole, last] = await Promise.all([
		table.boundingBox(),
		table.locator('tr').first().locator('td').last().boundingBox(),
	]);
	expect(last!.x + last!.width).toBeLessThanOrEqual(whole!.x + whole!.width);
});

for (const mode of ['steps', 'yjs']) {
	test(`${mode}: a coauthor sees cell spacing set and undone`, async ({ page }) => {
		await page.goto(`/collaboration.html?framework=vanilla&mode=${mode}`);
		const peers = ['#peer-a', '#peer-b'].map((peer) => page.locator(`${peer} docx-editor`));
		const [a, b] = peers as [Locator, Locator];
		await expect(b.locator('.ProseMirror')).toContainText('Shared document');
		await clickInEditor(a.locator('.ProseMirror'));
		await a.locator('[role="tab"][data-tab="insert"]').click();
		await a.getByRole('button', { name: 'Insert table', exact: true }).click();
		await a.locator('.table-picker [role="gridcell"][data-rows="2"][data-columns="2"]').click();
		await expect(b.locator('.ProseMirror table')).toHaveCount(1);
		await clickInEditor(a.locator('.ProseMirror td').first().locator('p'));
		await setSpacing(a, '0.1');
		await expect(b.locator('.ProseMirror table')).toHaveCSS('border-collapse', 'separate');
		const models = () =>
			Promise.all(
				peers.map((peer) =>
					peer.evaluate((element) => JSON.stringify((element as DocxEditorElement).documentModel)),
				),
			);
		const same = async () => {
			const [mine, theirs] = await models();
			return isDeepStrictEqual(JSON.parse(mine!), JSON.parse(theirs!));
		};
		await expect.poll(same).toBe(true);
		const spacings = async () =>
			(await models()).map(
				(model) =>
					(JSON.parse(model) as { blocks: Table[] }).blocks.find((block) => block.type === 'table')
						?.writtenProperties?.tblCellSpacing,
			);
		expect(await spacings()).toEqual([
			{ w: '72', type: 'dxa' },
			{ w: '72', type: 'dxa' },
		]);
		await a.locator('.ProseMirror').focus();
		await page.keyboard.press('Control+z');
		await expect(b.locator('.ProseMirror table')).toHaveCSS('border-collapse', 'collapse');
		await expect.poll(spacings).toEqual([undefined, undefined]);
	});
}
