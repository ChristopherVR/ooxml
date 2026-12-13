import { expect, test } from '@playwright/test';
import { goToCell, grid, newWorkbook, pageErrors, typeInActiveCell } from './helpers';

test('recalculates the desktop Excel IMEXP angle boundary when an input changes', async ({
	page,
}) => {
	const errors = pageErrors(page);
	await newWorkbook(page);
	await goToCell(page, 'A1');
	await typeInActiveCell(page, '134217728i');
	await goToCell(page, 'B1');
	await typeInActiveCell(page, '=IMEXP(A1)');
	const row = grid(page)
		.getByRole('row')
		.filter({ has: page.getByRole('rowheader', { name: '1', exact: true }) });
	const result = row.locator('[role=gridcell][aria-colindex="2"]');
	await expect(result).toHaveText('#NUM!');

	await goToCell(page, 'A1');
	await typeInActiveCell(page, '-1+134217728i');
	await expect(result).toHaveText('6.61334345850887E+307+6.61334345850887E+307i');
	expect(errors).toEqual([]);
});
