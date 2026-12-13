import { expect, test } from '@playwright/test';
import { goToCell, grid, newWorkbook, pageErrors, typeInActiveCell } from './helpers';

test('validates text counts again when the input cell changes', async ({ page }) => {
	const errors = pageErrors(page);
	await newWorkbook(page);
	await goToCell(page, 'A1');
	await typeInActiveCell(page, '-0.9');
	await goToCell(page, 'B1');
	await typeInActiveCell(page, '=RIGHT("abc",A1)');
	await goToCell(page, 'C1');
	await typeInActiveCell(page, '=MID("abc",1,A1)');
	await goToCell(page, 'D1');
	await typeInActiveCell(page, '=REPLACE("abc",1,A1,"x")');
	await goToCell(page, 'E1');
	await typeInActiveCell(page, '=REPT("z",A1)');
	const row = grid(page)
		.getByRole('row')
		.filter({ has: page.getByRole('rowheader', { name: '1', exact: true }) });
	const results = row.locator(
		'[role=gridcell]:is([aria-colindex="2"], [aria-colindex="3"], [aria-colindex="4"], [aria-colindex="5"])',
	);
	await expect(results).toHaveText(['#VALUE!', '#VALUE!', '#VALUE!', '#VALUE!']);

	await goToCell(page, 'A1');
	await typeInActiveCell(page, '1.9');
	await expect(results).toHaveText(['c', 'a', 'xbc', 'z']);
	expect(errors).toEqual([]);
});
