import { expect, test } from '@playwright/test';
import { cellError, createEditSession, createWorkbook, putCell, saveXlsx } from 'ooxml-core/xlsx';
import { editor, grid, landingFileInput, openLanding, pageErrors, ribbon } from './helpers';

test('a native XLSX print error setting changes printed text but not the worksheet', async ({
	page,
}) => {
	const workbook = createWorkbook();
	createEditSession(workbook).setPageSetup(0, { errors: 'dash' });
	const sheet = workbook.sheets[0]!;
	putCell(sheet, 0, 0, { value: cellError('#DIV/0!'), formula: '1/0' });
	putCell(sheet, 1, 0, { value: '#DIV/0!' });
	const errors = pageErrors(page);
	await openLanding(page);
	await (
		await landingFileInput(page)
	).setInputFiles({
		name: 'PrintErrors.xlsx',
		mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		buffer: Buffer.from(await saveXlsx(workbook)),
	});
	await expect(grid(page)).toBeVisible();
	await expect(grid(page)).toContainText('#DIV/0!');
	await ribbon(page).getByRole('tab', { name: 'Page Layout', exact: true }).click();
	await ribbon(page).locator('[data-command="page.preview"]').click();
	const preview = editor(page).locator('[data-dialog="print-preview"]');
	const cells = preview.frameLocator('iframe').locator('.xve-print-page td');
	await expect(cells).toHaveText(['--', '#DIV/0!']);
	expect(errors).toEqual([]);
});
