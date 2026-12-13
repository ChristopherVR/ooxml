import { expect, test } from '@playwright/test';
import { goToCell, grid, newWorkbook, pageErrors, typeInActiveCell } from './helpers';

test('recalculates a TIME formula with a negative fractional second', async ({ page }) => {
	const errors = pageErrors(page);
	await newWorkbook(page);
	await goToCell(page, 'A1');
	await typeInActiveCell(page, '-0.5');
	await goToCell(page, 'B1');
	await typeInActiveCell(page, '=SECOND(TIME(1,0,A1))');

	const row = grid(page)
		.getByRole('row')
		.filter({ has: page.getByRole('rowheader', { name: '1', exact: true }) });
	const result = row.locator('[role=gridcell][aria-colindex="2"]');
	await expect(result).toHaveText('59');

	await goToCell(page, 'A1');
	await typeInActiveCell(page, '0.9');
	await expect(result).toHaveText('0');
	expect(errors).toEqual([]);
});
