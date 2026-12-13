import { expect, test } from '@playwright/test';
import { createWorkbook, internStyle, putCell, saveXlsx, styleAt } from 'ooxml-core/xlsx';
import {
	goToCell,
	grid,
	landingFileInput,
	openLanding,
	pageErrors,
	typeInActiveCell,
} from './helpers';

test('recalculates CELL number format metadata from a saved worksheet style', async ({ page }) => {
	const workbook = createWorkbook();
	const styleId = internStyle(workbook, { ...styleAt(workbook, 0), numFmt: '0.00;[Red]-0.00' });
	putCell(workbook.sheets[0]!, 0, 0, { value: 2, styleId });
	const errors = pageErrors(page);
	await openLanding(page);
	await (
		await landingFileInput(page)
	).setInputFiles({
		name: 'FormatMetadata.xlsx',
		mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		buffer: Buffer.from(await saveXlsx(workbook)),
	});
	await expect(grid(page)).toBeVisible();
	await goToCell(page, 'B1');
	await typeInActiveCell(page, '=CELL("format",A1)');
	await expect(grid(page)).toContainText('F2-');
	expect(errors).toEqual([]);
});
