import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import { excelFixture } from './fixture-files';
import {
	clickRibbonControl,
	editor,
	FRAMEWORKS,
	goToCell,
	grid,
	openLanding,
	ribbon,
} from './helpers';

async function validationWorkbook(date1904: boolean, start: number): Promise<Buffer> {
	const zip = await JSZip.loadAsync(excelFixture('excel-1904.xlsx'));
	if (!date1904) {
		const part = 'xl/workbook.xml';
		const workbook = await zip.file(part)!.async('string');
		zip.file(part, workbook.replace('date1904="1"', 'date1904="0"'));
	}
	const part = 'xl/worksheets/sheet1.xml';
	const sheet = await zip.file(part)!.async('string');
	// July 5–7, 2011 in the chosen date system.
	const rule =
		'<dataValidations count="1"><dataValidation type="date" showErrorMessage="1" sqref="B2">' +
		`<formula1>${start}</formula1><formula2>${start + 2}</formula2></dataValidation></dataValidations>`;
	zip.file(part, sheet.replace('</sheetData>', '</sheetData>' + rule));
	return zip.generateAsync({ type: 'nodebuffer' });
}

const cases = [
	...FRAMEWORKS.map((framework) => ({ framework, date1904: true })),
	{ framework: 'vanilla', date1904: false },
];
for (const { framework, date1904 } of cases) {
	test(`date validation uses the workbook's ${date1904 ? 1904 : 1900} date system (${framework})`, async ({
		page,
	}) => {
		// Microsoft's date-systems example gives the serial for July 5, 2011 in both calendars.
		const start = date1904 ? 39267 : 40729;
		await openLanding(page, framework);
		await page.locator('#landing-file').setInputFiles({
			name: 'date-validation.xlsx',
			mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
			buffer: await validationWorkbook(date1904, start),
		});
		await expect(grid(page)).toBeVisible();
		await goToCell(page, 'B2');
		const openRule = async () => {
			await ribbon(page).getByRole('tab', { name: 'Data', exact: true }).click();
			await clickRibbonControl(
				page,
				ribbon(page).locator('[data-command="data.validation"]').first(),
			);
		};
		await openRule();
		const dialog = editor(page).locator('[data-dialog="data-validation"]');
		const min = dialog.getByLabel('Minimum:', { exact: true });
		const max = dialog.getByLabel('Maximum:', { exact: true });
		await expect(min).toHaveValue('7/5/2011');
		await expect(max).toHaveValue('7/7/2011');
		await min.fill('2011-07-06');
		await dialog.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(dialog).toBeHidden();

		const [download] = await Promise.all([
			page.waitForEvent('download'),
			editor(page)
				.getByRole('toolbar', { name: 'Quick access', exact: true })
				.getByRole('button', { name: 'Save', exact: true })
				.click(),
		]);
		const path = await download.path();
		if (!path) throw new Error('Saved workbook was not downloaded');
		const zip = await JSZip.loadAsync(await readFile(path));
		const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
		expect(sheet).toContain(`<formula1>${start + 1}</formula1>`);
		expect(sheet).toContain(`<formula2>${start + 2}</formula2>`);
		await openRule();
		await expect(min).toHaveValue('7/6/2011');
		await expect(max).toHaveValue('7/7/2011');
	});
}
