import { expect, test } from '@playwright/test';
import { goToCell, grid, newWorkbook, pageErrors, typeInActiveCell } from './helpers';

test('reports the Excel SHEETS error and accepts a cell reference instead', async ({ page }) => {
	const errors = pageErrors(page);
	await newWorkbook(page);
	await goToCell(page, 'B1');
	await typeInActiveCell(page, '=SHEETS("Sheet1")');

	const row = grid(page)
		.getByRole('row')
		.filter({ has: page.getByRole('rowheader', { name: '1', exact: true }) });
	const result = row.locator('[role=gridcell][aria-colindex="2"]');
	await expect(result).toHaveText('#N/A');

	await goToCell(page, 'B1');
	await typeInActiveCell(page, '=SHEETS(1/0)');
	await expect(result).toHaveText('#DIV/0!');

	await goToCell(page, 'B1');
	await typeInActiveCell(page, '=SHEETS(A1)');
	await expect(result).toHaveText('1');
	expect(errors).toEqual([]);
});
