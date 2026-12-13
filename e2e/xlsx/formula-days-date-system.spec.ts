import { expect, test } from '@playwright/test';
import { createWorkbook, putCell, saveXlsx } from 'ooxml-core/xlsx';
import {
	goToCell,
	grid,
	landingFileInput,
	openLanding,
	pageErrors,
	typeInActiveCell,
} from './helpers';

test('rechecks a DAYS formula at the end of the workbook 1904 calendar', async ({ page }) => {
	const workbook = createWorkbook();
	workbook.date1904 = true;
	putCell(workbook.sheets[0]!, 0, 0, { value: 2957004 });
	const errors = pageErrors(page);

	await openLanding(page);
	await (
		await landingFileInput(page)
	).setInputFiles({
		name: 'dates-1904.xlsx',
		mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		buffer: Buffer.from(await saveXlsx(workbook)),
	});
	await expect(grid(page)).toBeVisible();
	await goToCell(page, 'B1');
	await typeInActiveCell(page, '=DAYS(A1,0)');
	const row = grid(page)
		.getByRole('row')
		.filter({ has: page.getByRole('rowheader', { name: '1', exact: true }) });
	const result = row.locator('[role=gridcell][aria-colindex="2"]');
	await expect(result).toHaveText('#NUM!');

	await goToCell(page, 'A1');
	await typeInActiveCell(page, '2957003.75');
	await expect(result).toHaveText('2957003');
	expect(errors).toEqual([]);
});
