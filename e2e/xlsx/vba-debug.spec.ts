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
} from './helpers';

async function debugBook() {
	const bytes = await readFile(
		new URL('../../src/core/vba/__fixtures__/vba-excel.xlsm', import.meta.url),
	);
	const read = await readVbaProject(bytes);
	if (read.status !== 'ok') throw new Error('Expected Excel project');
	for (const module of read.project.modules())
		read.project.setModuleCode(module.name, 'Option Explicit');
	read.project.setModuleCode(
		'Module1',
		`Option Explicit

Public Sub UpdateTotal()
    Dim subtotal As Long
    Dim fee As Long
    subtotal = 120
    fee = 15
    AddFee subtotal, fee
    Range("B2").Value = subtotal
    Debug.Print subtotal
End Sub

Private Sub AddFee(ByRef amount As Long, ByVal fee As Long)
    amount = amount + fee
End Sub`,
	);
	return Buffer.from((await saveVbaProject(bytes, read.project)).bytes);
}

for (const framework of FRAMEWORKS)
	test(`${framework}: debug a worksheet macro and inspect a ByRef call after consent`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		await (
			await landingFileInput(page)
		).setInputFiles({
			name: 'Invoice.xlsm',
			mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12',
			buffer: await debugBook(),
		});
		await expect(grid(page)).toBeVisible();
		const host = editor(page);
		const value = () =>
			host.evaluate((node) => {
				const { workbook } = node as unknown as {
					workbook: { sheets: { rows: Map<number, Map<number, { value: unknown }>> }[] };
				};
				return workbook.sheets[0]!.rows.get(1)?.get(1)?.value ?? null;
			});
		const original = await value();
		await goToCell(page, 'A1');
		await page.keyboard.press('Alt+F8');
		const macros = host.locator('office-ui-vba-macros-dialog');
		await macros.getByRole('option', { name: /UpdateTotal/ }).click();
		const step = macros.getByRole('button', { name: 'Step Into' });
		await expect(step).toBeDisabled();
		await macros.getByRole('button', { name: 'Enable Content' }).click();
		await step.click();
		const ide = host.locator('office-ui-vba-editor');
		const pane = ide.locator('office-ui-vba-code-pane:not([hidden])');
		const status = ide.locator('.running');
		const current = pane.locator('.number[data-next]');
		const stack = ide.getByRole('combobox', { name: 'Call stack' });
		await expect(current).toHaveText('6');
		await expect(pane.locator('textarea')).toHaveAttribute('readonly', '');
		await page.keyboard.press('F8');
		await expect(current).toHaveText('7');
		const locals = ide.getByRole('table', { name: 'Locals' });
		await expect(locals).toContainText('120');
		await locals.getByRole('button', { name: 'Watch subtotal' }).click();
		await page.keyboard.press('Shift+F8');
		await expect(current).toHaveText('8');
		await page.keyboard.press('F8');
		await expect(status).toContainText('AddFee');
		await expect(current).toHaveText('14');
		await expect(stack.locator('option')).toHaveCount(2);
		await expect(locals).toContainText('120');
		await expect(locals).toContainText('15');
		await expect(ide.getByRole('button', { name: 'Clear Immediate window' })).toHaveCount(0);
		await stack.selectOption({ index: 1 });
		await expect(current).toHaveText('8');
		await ide.getByRole('tab', { name: 'Watches' }).click();
		const watches = ide.getByRole('table', { name: 'Watches' });
		await expect(watches).toContainText('120');
		await ide.getByRole('textbox', { name: 'Expression' }).fill('subtotal + fee > 140');
		await page.keyboard.press('Enter');
		const watched = watches.getByRole('row', { name: /subtotal \+ fee/ });
		await expect(watched).toContainText('False');
		await ide.getByRole('tab', { name: 'Immediate' }).click();
		const immediate = ide.getByRole('textbox', { name: 'Immediate statement' });
		await immediate.fill('?subtotal * 2');
		await immediate.press('Shift+Enter');
		await immediate.pressSequentially('?fee + 1000');
		await immediate.press('Enter');
		await expect(ide.getByRole('log')).toContainText(/240\s*1015/);
		await ide.getByRole('button', { name: 'Clear Immediate window' }).click();
		await ide.getByRole('tab', { name: 'Watches' }).click();
		await page.keyboard.press('Control+Shift+F8');
		await expect(current).toHaveText('9');
		await expect(watches).toContainText('135');
		await expect(watched).toContainText('True');
		expect(await value()).toEqual(original);
		await page.keyboard.press('F5');
		await expect.poll(value).toBe(135);
		await expect(status).toHaveCount(0);
		await expect(watched).toContainText('Out of scope');
		const pinned = watches.getByRole('row', { name: /Remove watch for subtotal subtotal/ });
		await expect(pinned).toContainText('Out of scope');
		await expect(watches).not.toContainText('135');
		const point = pane.locator('.number[data-line="9"]');
		await point.click();
		await expect(point).toHaveAttribute('data-breakpoint', '');
		await ide.getByRole('tab', { name: 'Breakpoints' }).click();
		const condition = ide.getByRole('textbox', { name: 'Condition for Module1, line 9' });
		await condition.fill('subtotal > 1000');
		await condition.press('Enter');
		await expect(point).toHaveAttribute('data-condition', '');
		await ide.getByRole('button', { name: 'Run Sub' }).click();
		await ide.getByRole('tab', { name: 'Immediate' }).click();
		await expect(ide.getByRole('log')).toContainText(/135\s*135/);
		await expect(status).toHaveCount(0);
		await ide.getByRole('tab', { name: 'Breakpoints' }).click();
		// The key runs the macro while the field still has focus.
		await condition.fill('subtotal = 135');
		await condition.press('F5');
		await expect(current).toHaveText('9');
		await ide.getByRole('button', { name: 'Reset' }).click();
		await expect(status).toHaveCount(0);
		await pane.locator('textarea').focus();
		await page.keyboard.press('Control+Shift+F9');
		await expect(pane.locator('.number[data-breakpoint]')).toHaveCount(0);
		expect(errors).toEqual([]);
	});
