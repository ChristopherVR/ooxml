import { expect, test } from '@playwright/test';
import { goToCell, grid, newWorkbook, pageErrors, typeInActiveCell } from './helpers';

test('recalculates TRUNC at a precision beyond the finite decimal range', async ({ page }) => {
	const errors = pageErrors(page);
	await newWorkbook(page);
	await goToCell(page, 'A1');
	await typeInActiveCell(page, '-309');
	await goToCell(page, 'B1');
	await typeInActiveCell(page, '=TRUNC(123.45,A1)');

	const row = grid(page)
		.getByRole('row')
		.filter({ has: page.getByRole('rowheader', { name: '1', exact: true }) });
	const result = row.locator('[role=gridcell][aria-colindex="2"]');
	await expect(result).toHaveText('0');

	await goToCell(page, 'A1');
	await typeInActiveCell(page, '-1');
	await expect(result).toHaveText('120');
	expect(errors).toEqual([]);
});
