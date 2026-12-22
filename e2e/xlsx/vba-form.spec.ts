import { expect, test, type Page } from '@playwright/test';
import {
	buildFormWorkbook,
	choiceStreams,
	rangeStreams,
} from '../../src/core/vba/test-support/form-workbook';
import {
	editor,
	FRAMEWORKS,
	grid,
	landingFileInput,
	openLanding,
	pageErrors,
	goToCell,
} from './helpers';

function valueAtB2(page: Page) {
	return editor(page).evaluate((node) => {
		const { workbook } = node as unknown as {
			workbook: { sheets: { rows: Map<number, Map<number, { value: unknown }>> }[] };
		};
		return workbook.sheets[0]!.rows.get(1)?.get(1)?.value ?? null;
	});
}

// The first workbook compiles the core's sources, which must not use up a test's own time.
test.beforeAll(async () => {
	test.setTimeout(180_000);
	await buildFormWorkbook();
});

/** Opens a workbook with a form, enables its macros and returns how to show the form. */
async function openForm(page: Page, workbook: Uint8Array) {
	await (
		await landingFileInput(page)
	).setInputFiles({
		name: 'Contacts.xlsm',
		mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12',
		buffer: Buffer.from(workbook),
	});
	await expect(grid(page)).toBeVisible();
	const host = editor(page);
	const form = host.locator('office-ui-vba-user-form dialog');
	await expect(form).toHaveCount(0);
	await host
		.locator('office-ui-vba-trust-bar')
		.getByRole('button', { name: 'Enable Content' })
		.click();
	await expect(form).toHaveCount(0);
	const show = async () => {
		await goToCell(page, 'A1');
		await page.keyboard.press('Alt+F8');
		const macros = host.locator('office-ui-vba-macros-dialog');
		await macros.getByRole('option', { name: /ShowForm/ }).click();
		await macros.getByRole('button', { name: 'Run', exact: true }).click();
		await expect(form).toBeVisible();
	};
	return { form, show };
}

for (const framework of FRAMEWORKS)
	test(`${framework}: Excel UserForm edits the open workbook through the sandbox`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		const { form, show } = await openForm(page, await buildFormWorkbook({ modal: true }));
		await show();
		await expect(form.getByRole('heading')).toHaveText('Contact details');
		const field = form.getByRole('textbox', { name: 'Name' });
		await expect(field).toHaveValue('Guest');
		await field.fill('Taylor');
		await form.getByRole('checkbox', { name: 'Ready' }).check();
		await form.getByRole('button', { name: 'Save' }).click();
		await expect.poll(() => valueAtB2(page)).toBe('Taylor');
		await expect(form).toHaveCount(0);
		await show();
		await expect(field).toHaveValue('Taylor');
		await page.keyboard.press('Escape');
		await expect(form).toHaveCount(0);
		expect(await valueAtB2(page)).toBe('Taylor');
		expect(errors).toEqual([]);
	});

for (const framework of FRAMEWORKS) {
	test(`${framework}: a form with choices works from the keyboard`, async ({ page }) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		const { form, show } = await openForm(
			page,
			await buildFormWorkbook({
				modal: true,
				streams: choiceStreams,
				code: `Private Sub UserForm_Initialize()
Cities.List = Array("Oslo", "Bern", "Lima")
Carriers.AddItem "Air"
Carriers.AddItem "Sea"
Country.AddItem "Norway"
End Sub
Private Sub Cities_Click()
Caption = Cities.Value & " " & Cities.ListIndex
End Sub
Private Sub Carriers_Change()
Caption = "by " & LCase(Carriers.Value)
End Sub
Private Sub Express_Click()
Caption = "express " & Express.Value
End Sub
Private Sub Ship_Click()
Caption = "ship"
End Sub`,
			}),
		);
		await show();
		const heading = form.getByRole('heading');
		const [pickup, ship] = [form.getByRole('radio').first(), form.getByRole('radio').nth(1)];
		await expect(pickup).toBeFocused();
		await page.keyboard.press('ArrowDown');
		await expect(heading).toHaveText('ship');
		await expect(ship).toBeChecked();
		await expect(pickup).not.toBeChecked();
		await page.keyboard.press('Tab');
		const express = form.getByRole('button', { pressed: true });
		await expect(express).toBeFocused();
		await page.keyboard.press('Space');
		await expect(heading).toHaveText('express False');
		await page.keyboard.press('Tab');
		const cities = form.getByRole('listbox', { name: 'Cities' });
		await expect(cities).toBeFocused();
		await page.keyboard.press('ArrowDown');
		await page.keyboard.press('ArrowDown');
		await expect(heading).toHaveText('Bern 1');
		const carriers = form.locator('select:not([size])');
		await carriers.selectOption({ label: 'Sea' });
		await expect(heading).toHaveText('by sea');
		const country = form.getByRole('combobox', { name: 'Country' });
		await expect(country).toHaveValue('Australia');
		await country.fill('Norway');
		await expect(country).toHaveValue('Norway');
		await page.keyboard.press('Escape');
		await expect(form).toHaveCount(0);
		expect(errors).toEqual([]);
	});

	test(`${framework}: a form scrolls and steps, and the dialog keeps the focus inside`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		const { form, show } = await openForm(
			page,
			await buildFormWorkbook({
				modal: true,
				streams: rangeStreams,
				code: `Private moves As Long
Private Sub Quantity_Scroll()
moves = moves + 1
End Sub
Private Sub Quantity_Change()
Caption = Quantity.Value & IIf(moves > 0, " dragged", " stepped")
moves = 0
End Sub
Private Sub HeightBox_Change()
Caption = "height " & HeightBox.Value
End Sub`,
			}),
		);
		await show();
		const heading = form.getByRole('heading');
		const spin = form.getByRole('spinbutton').first();
		await expect(spin).toBeFocused();
		await page.keyboard.press('ArrowUp');
		await expect(heading).toHaveText(/^height 1\d$/);
		const before = await heading.textContent();
		await spin.locator('button').last().click();
		await expect(heading).toHaveText('height 9');
		expect(before).not.toBe('height 9');
		await expect(spin).toBeFocused();
		const quantity = form.getByRole('slider', { name: 'Quantity' });
		await quantity.focus();
		await page.keyboard.press('End');
		await expect(heading).toHaveText('50 stepped');
		await page.keyboard.press('Home');
		await expect(heading).toHaveText('200 stepped');
		// Min is at the top (or left), so dragging away from it lowers the value.
		const box = (await quantity.boundingBox())!;
		const upright = box.height > box.width;
		const point = (part: number) =>
			upright
				? ([box.x + box.width / 2, box.y + box.height * part] as const)
				: ([box.x + box.width * part, box.y + box.height / 2] as const);
		// Beside the scroll box a click moves by LargeChange and is no drag.
		await page.mouse.click(...point(0.8));
		await expect(heading).toHaveText(/ stepped$/);
		await expect(heading).not.toHaveText('200 stepped');
		await page.keyboard.press('Home');
		await expect(heading).toHaveText('200 stepped');
		const start = Math.min(8 / Math.max(box.width, box.height), 0.4);
		await page.mouse.move(...point(start));
		await page.mouse.down();
		await page.mouse.move(...point(0.5), { steps: 4 });
		await page.mouse.move(...point(0.7), { steps: 4 });
		await page.mouse.up();
		await expect(heading).toHaveText(/^\d+ dragged$/);
		expect(Number.parseInt((await heading.textContent())!, 10)).toBeLessThan(125);
		await page.keyboard.press('Escape');
		await expect(form).toHaveCount(0);
		expect(errors).toEqual([]);
	});

	test(`${framework}: a list of single rows toggles them with plain clicks and Space`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		const { form, show } = await openForm(
			page,
			await buildFormWorkbook({
				modal: true,
				streams: choiceStreams,
				code: `Private Sub UserForm_Initialize()
Cities.MultiSelect = fmMultiSelectMulti
Cities.List = Array("Oslo", "Bern", "Lima")
End Sub
Private Sub Cities_Change()
Dim i As Long, text As String
For i = 0 To Cities.ListCount - 1
If Cities.Selected(i) Then text = text & Cities.List(i) & " "
Next
Caption = "[" & text & "] " & Cities.ListIndex
End Sub`,
			}),
		);
		await show();
		const heading = form.getByRole('heading');
		const cities = form.getByRole('listbox', { name: 'Cities' });
		const row = (name: string) => cities.getByRole('option', { name });
		await row('Oslo').click();
		await expect(heading).toHaveText('[Oslo ] 0');
		await row('Lima').click();
		await expect(heading).toHaveText('[Oslo Lima ] 2');
		await expect(cities).toBeFocused();
		await row('Oslo').click();
		await expect(heading).toHaveText('[Lima ] 0');
		await page.keyboard.press('ArrowDown');
		await page.keyboard.press('Space');
		await expect(heading).toHaveText('[Bern Lima ] 1');
		await expect(row('Bern')).toHaveAttribute('aria-selected', 'true');
		await expect(row('Oslo')).toHaveAttribute('aria-selected', 'false');
		await page.keyboard.press('End');
		await page.keyboard.press('Space');
		await expect(heading).toHaveText('[Bern ] 2');
		await expect(cities).toHaveAttribute(
			'aria-activedescendant',
			(await row('Lima').getAttribute('id'))!,
		);
		await page.keyboard.press('Escape');
		await expect(form).toHaveCount(0);
		expect(errors).toEqual([]);
	});
}
