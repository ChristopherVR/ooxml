import { expect, test } from '@playwright/test';
import { goToCell, grid, newWorkbook, pageErrors, typeInActiveCell } from './helpers';

test('recalculates alternate ROMAN forms and surfaces invalid forms', async ({ page }) => {
	const errors = pageErrors(page);
	await newWorkbook(page);
	await goToCell(page, 'A1');
	await typeInActiveCell(page, '4');
	await goToCell(page, 'B1');
	await typeInActiveCell(page, '=ROMAN(499,A1)');

	const row = grid(page)
		.getByRole('row')
		.filter({ has: page.getByRole('rowheader', { name: '1', exact: true }) });
	const result = row.locator('[role=gridcell][aria-colindex="2"]');
	await expect(result).toHaveText('ID');

	await goToCell(page, 'A1');
	await typeInActiveCell(page, '2.5');
	await expect(result).toHaveText('XDIX');
	await goToCell(page, 'A1');
	await typeInActiveCell(page, '5');
	await expect(result).toHaveText('#VALUE!');
	expect(errors).toEqual([]);
});
