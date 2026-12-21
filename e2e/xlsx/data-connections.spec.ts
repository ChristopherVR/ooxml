import { expect, test, type Page } from '@playwright/test';
import { excelFixture, openFixture } from './fixture-files';
import {
	clickRibbonControl,
	editor,
	formulaBarValue,
	FRAMEWORKS,
	goToCell,
	pageErrors,
	ribbon,
	sheetTabs,
} from './helpers';

// excel-external-links.xlsx (Excel, Workbook.LinkSources): A1 =[1]Data!$A$1 (5), A2 =[1]Data!$A$2*2,
// A3 =[2]Data!$B$1, A4 =SUM([1]Data!$A$1:$A$2), B1 =LinkedName+1; links srcA.xlsx and srcC.xlsx.
// excel-link-source-b.xlsx is Excel's srcB.xlsx: Data!A1 = 50, A2 = 7.
// excel-connection-text-query.xlsx: a text query table "people" at A1:B3 on Sheet1.
const dialog = (page: Page, name: string) => editor(page).locator(`[data-dialog="${name}"]`);
const button = (page: Page, name: string, label: string) =>
	dialog(page, name).locator('button.xve-btn', { hasText: label });

async function openFromData(page: Page, command: string) {
	await ribbon(page).getByRole('tab', { name: 'Data', exact: true }).click();
	await clickRibbonControl(page, ribbon(page).locator(`[data-command="${command}"]`));
}

/** Gives the editor the host data providers a real host would supply (fake, in memory). */
async function provideData(page: Page, linked: number[]) {
	await editor(page).evaluate((node, bytes) => {
		(node as unknown as { customization: unknown }).customization = {
			dataSources: {
				linkedWorkbooks: {
					resolve: async () => ({ bytes: new Uint8Array(bytes), name: 'srcB.xlsx' }),
				},
				connections: {
					refresh: async () => ({
						columns: ['Name', 'Age'],
						rows: [
							['Ann', 31],
							['Bob', 42],
							['Cy', 5],
						],
					}),
				},
			},
		};
	}, linked);
}

for (const framework of FRAMEWORKS) {
	test(`${framework}: Edit Links updates from the host, then breaks a link`, async ({ page }) => {
		const errors = pageErrors(page);
		await openFixture(page, framework, 'excel-external-links.xlsx');
		await goToCell(page, 'A1');
		await expect.poll(() => formulaBarValue(page)).toBe('=[1]Data!$A$1');

		await openFromData(page, 'data.edit-links');
		const links = dialog(page, 'edit-links');
		await expect(links.getByRole('option')).toHaveText(['[1] srcA.xlsx', '[2] srcC.xlsx']);
		// Without a provider the user picks a file. Update Values must not silently switch sources.
		const update = button(page, 'edit-links', 'Update Values');
		await expect(update).toBeEnabled();
		await expect(update).toHaveAttribute('title', /Choose the linked file/);
		const [chooser] = await Promise.all([page.waitForEvent('filechooser'), update.click()]);
		await chooser.setFiles({
			name: 'srcB.xlsx',
			mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
			buffer: Buffer.from(excelFixture('excel-link-source-b.xlsx')),
		});
		await expect(links.getByRole('status')).toContainText(
			'Choose the linked file or use Change Source',
		);
		await expect(links.getByRole('option')).toHaveText(['[1] srcA.xlsx', '[2] srcC.xlsx']);
		await button(page, 'edit-links', 'Close').click();

		// A read only workbook lists its links but changes none of them.
		await editor(page).evaluate((node) => {
			(node as unknown as { readOnly: boolean }).readOnly = true;
		});
		await openFromData(page, 'data.edit-links');
		await links.getByRole('option').first().click();
		await expect(update).toBeDisabled();
		await expect(update).toHaveAttribute('title', /read only/);
		await expect(button(page, 'edit-links', 'Break Link')).toBeDisabled();
		await expect(button(page, 'edit-links', 'Break Link')).toHaveAttribute('title', /read only/);
		await button(page, 'edit-links', 'Close').click();
		await editor(page).evaluate((node) => {
			(node as unknown as { readOnly: boolean }).readOnly = false;
		});

		await provideData(page, [...excelFixture('excel-link-source-b.xlsx')]);
		await openFromData(page, 'data.edit-links');
		await links.getByRole('option').first().click();
		await button(page, 'edit-links', 'Update Values').click();
		await button(page, 'edit-links', 'Close').click();
		await goToCell(page, 'A2');
		await expect
			.poll(() => editor(page).evaluate((node) => node.shadowRoot!.textContent))
			.toContain('14');
		await goToCell(page, 'A4');
		await expect.poll(() => formulaBarValue(page)).toBe('=SUM([1]Data!$A$1:$A$2)');

		await openFromData(page, 'data.edit-links');
		await links.getByRole('option').first().click();
		await button(page, 'edit-links', 'Break Link').click();
		await dialog(page, 'confirm').getByRole('button', { name: 'Break Link' }).click();
		await expect(links.getByRole('option')).toHaveText(['[1] srcC.xlsx']);
		await button(page, 'edit-links', 'Close').click();
		await goToCell(page, 'A4');
		await expect.poll(() => formulaBarValue(page)).toBe('57');
		await goToCell(page, 'A3');
		await expect.poll(() => formulaBarValue(page)).toBe('=[1]Data!$B$1');
		expect(errors).toEqual([]);
	});

	test(`${framework}: Queries & Connections edits properties and refreshes through the host`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openFixture(page, framework, 'excel-connection-text-query.xlsx');
		await openFromData(page, 'data.queries-connections');
		const pane = editor(page).locator('[data-pane="queries-connections"]');
		await expect(pane.getByRole('option')).toHaveText(['people']);
		const refresh = pane.getByRole('button', { name: 'Refresh', exact: true });
		await expect(refresh).toBeDisabled();
		await expect(refresh).toHaveAttribute('title', /provide its data/);

		await pane.getByRole('button', { name: 'Properties...', exact: true }).click();
		const props = dialog(page, 'connection-properties');
		await props.getByLabel('Connection name:').fill('People list');
		await props.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(pane.getByRole('option')).toHaveText(['People list']);

		// The pane stays open beside the sheet while the host's data comes in.
		await provideData(page, []);
		await expect(refresh).toBeEnabled();
		await refresh.click();
		await expect(pane.getByRole('status')).toContainText('3 row(s) loaded.');
		await goToCell(page, 'A4');
		await expect.poll(() => formulaBarValue(page)).toBe('Cy');
		await pane.getByRole('button', { name: 'Close', exact: true }).click();
		await expect(pane).toBeHidden();
		expect(errors).toEqual([]);
	});

	test(`${framework}: Get Data from Text/CSV adds a sheet with a table`, async ({ page }) => {
		const errors = pageErrors(page);
		await openFixture(page, framework, 'excel-connection-text-query.xlsx');
		await editor(page).getByRole('button', { name: 'File', exact: true }).click();
		await editor(page).getByRole('button', { name: 'Options', exact: true }).click();
		const options = editor(page).locator('office-ui-options-dialog');
		await options.getByRole('tab', { name: 'Data', exact: true }).click();
		await options.getByRole('checkbox', { name: /Remove leading zeros/ }).uncheck();
		await options.getByRole('button', { name: 'OK', exact: true }).click();
		await ribbon(page).getByRole('tab', { name: 'Data', exact: true }).click();
		await clickRibbonControl(page, ribbon(page).getByRole('button', { name: 'Get Data' }));
		const chooser = page.waitForEvent('filechooser');
		await page.getByRole('menuitem', { name: 'From Text/CSV' }).click();
		await (
			await chooser
		).setFiles({
			name: 'stock.csv',
			mimeType: 'text/csv',
			buffer: Buffer.from('Item,Qty\n00123,1234567890123456789\nNut,20\n'),
		});
		const warnings = dialog(page, 'csv-conversions');
		await expect(warnings).toContainText('lost digits');
		await expect(warnings).not.toContainText('lost its leading zeros');
		await warnings.getByRole('button', { name: 'Close', exact: true }).last().click();
		await expect(sheetTabs(page).getByText('stock', { exact: true })).toBeVisible();
		await goToCell(page, 'A2');
		await expect.poll(() => formulaBarValue(page)).toBe("'00123");
		// Other sources are listed but off, with the reason.
		await clickRibbonControl(page, ribbon(page).getByRole('button', { name: 'Get Data' }));
		const web = page.getByRole('menuitem', { name: 'From Web' });
		await expect(web).toBeDisabled();
		expect(errors).toEqual([]);
	});
}
