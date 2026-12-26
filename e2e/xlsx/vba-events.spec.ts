import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import { readVbaProject, saveVbaProject } from 'ooxml-core/vba';
import {
	editor,
	FRAMEWORKS,
	goToCell,
	grid,
	landingFileInput,
	openLanding,
	pageErrors,
	typeInActiveCell,
} from './helpers';

async function eventBook() {
	const bytes = await readFile(
		new URL('../../src/core/vba/__fixtures__/vba-excel.xlsm', import.meta.url),
	);
	const read = await readVbaProject(bytes);
	if (read.status !== 'ok') throw new Error('Expected Excel project');
	read.project.setModuleCode('Module1', 'Option Explicit');
	read.project.setModuleCode(
		'Sheet1',
		`Private Sub Worksheet_Change(ByVal Target As Range)
If Target.Column <> 1 Then Exit Sub
Application.EnableEvents = False
Range("C1").Value = Target.Address & ":" & Target.Value2
Application.EnableEvents = True
End Sub
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
Application.EnableEvents = False
Range("D1").Value = Target.Address
Application.EnableEvents = True
End Sub`,
	);
	read.project.setModuleCode(
		'ThisWorkbook',
		`Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
Application.EnableEvents = False
Range("E1").Value = Sh.Name & Target.Address
Application.EnableEvents = True
End Sub`,
	);
	return Buffer.from((await saveVbaProject(bytes, read.project)).bytes);
}

for (const framework of FRAMEWORKS)
	test(`${framework}: Excel events follow edits and selection only after consent`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		await (
			await landingFileInput(page)
		).setInputFiles({
			name: 'Events.xlsm',
			mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12',
			buffer: await eventBook(),
		});
		await expect(grid(page)).toBeVisible();
		const trust = editor(page).locator('office-ui-vba-trust-bar');
		await expect(trust).toBeVisible();
		const output = () =>
			editor(page).evaluate((node) => {
				const { workbook } = node as unknown as {
					workbook: { sheets: { rows: Map<number, Map<number, { value: unknown }>> }[] };
				};
				const row = workbook.sheets[0]!.rows.get(0);
				return [2, 3, 4].map((i) => row?.get(i)?.value ?? null);
			});
		await goToCell(page, 'A2');
		await typeInActiveCell(page, 'Before');
		expect(await output()).toEqual([null, null, null]);
		await trust.getByRole('button', { name: 'Enable Content' }).click();
		await goToCell(page, 'A4');
		await expect.poll(output).toEqual([null, '$A$4', null]);
		await typeInActiveCell(page, 'After');
		await expect.poll(output).toEqual(['$A$4:After', '$A$5', 'Sheet1$A$4']);
		expect(errors).toEqual([]);
	});

test('a double-click in the page layout view asks its handler and then edits', async ({ page }) => {
	const bytes = await readFile(
		new URL('../../src/core/vba/__fixtures__/vba-excel.xlsm', import.meta.url),
	);
	const read = await readVbaProject(bytes);
	if (read.status !== 'ok') throw new Error('Expected Excel project');
	read.project.setModuleCode('Module1', 'Option Explicit');
	read.project.setModuleCode(
		'Sheet1',
		`Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
Range("H1").Value = Range("H1").Value & Target.Row & ";"
Cancel = Target.Row = 4
End Sub`,
	);
	await openLanding(page);
	await (
		await landingFileInput(page)
	).setInputFiles({
		name: 'Clicks.xlsm',
		mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12',
		buffer: Buffer.from((await saveVbaProject(bytes, read.project)).bytes),
	});
	await expect(grid(page)).toBeVisible();
	await editor(page)
		.locator('office-ui-vba-trust-bar')
		.getByRole('button', { name: 'Enable Content' })
		.click();
	const tab = editor(page).locator('#tab-view');
	await tab.click();
	await editor(page).getByRole('button', { name: 'Page Layout' }).first().click();
	const heading = (row: number) =>
		editor(page).locator('.xpl-rowhdr').getByText(String(row), { exact: true }).first();
	const log = () =>
		editor(page).evaluate((node) => {
			const { workbook } = node as unknown as {
				workbook: { sheets: { rows: Map<number, Map<number, { value: unknown }>> }[] };
			};
			return workbook.sheets[0]!.rows.get(0)?.get(7)?.value ?? null;
		});
	const box = editor(page).locator('.xpl-edit');
	let seen = '';
	// The handler's own edit draws the pages again, which must not close the box.
	for (const row of [3, 4, 5]) {
		// Null while the pages are drawn again.
		let at = await heading(row).boundingBox();
		await expect.poll(async () => (at = await heading(row).boundingBox())).not.toBeNull();
		if (!at) throw new Error(`Expected the heading of row ${row}`);
		await page.mouse.dblclick(at.x + at.width + 30, at.y + at.height / 2);
		seen += `${row};`;
		await expect.poll(log).toBe(seen);
		if (row === 4) await expect(box).toHaveCount(0);
		else {
			await expect(box).toBeFocused();
			await page.keyboard.press('Escape');
		}
	}
});
