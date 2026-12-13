import { expect, test } from '@playwright/test';
import { goToCell, grid, newWorkbook, pageErrors, typeInActiveCell } from './helpers';

test('recalculates Excel NUMBERVALUE accounting text and rejects colliding separators', async ({
	page,
}) => {
	const errors = pageErrors(page);
	await newWorkbook(page);
	await goToCell(page, 'A1');
	await typeInActiveCell(page, '=NUMBERVALUE("(1,234.5)",".",",")');
	await expect(grid(page)).toContainText('-1234.5');
	await goToCell(page, 'B1');
	await typeInActiveCell(page, '=NUMBERVALUE("12",".",".")');
	await expect(grid(page)).toContainText('#VALUE!');
	expect(errors).toEqual([]);
});
