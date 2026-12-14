import { expect, test } from '@playwright/test';
import { goToCell, grid, newWorkbook, pageErrors, typeInActiveCell } from './helpers';

test('GCD accepts the exact Excel integer limit but rejects larger inputs', async ({ page }) => {
	const errors = pageErrors(page);
	await newWorkbook(page);
	await goToCell(page, 'A1');
	await typeInActiveCell(page, '=2^53+2');
	await goToCell(page, 'B1');
	await typeInActiveCell(page, '=GCD(A1,2)');

	const row = grid(page)
		.getByRole('row')
		.filter({ has: page.getByRole('rowheader', { name: '1', exact: true }) });
	const result = row.locator('[role=gridcell][aria-colindex="2"]');
	await expect(result).toHaveText('#NUM!');

	await goToCell(page, 'A1');
	await typeInActiveCell(page, '=2^53');
	await expect(result).toHaveText('2');
	expect(errors).toEqual([]);
});
