import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import { loadWorkbook } from 'ooxml-core/xlsx/load';
import {
	editor,
	editorProperty,
	FRAMEWORKS,
	formulaBarValue,
	goToCell,
	grid,
	landingFileInput,
	openLanding,
	pageErrors,
	sheetTabs,
	typeInActiveCell,
} from './helpers';

const filename = 'linked-formulas.xlsb';
const fixture = new URL('../../src/core/xlsx/__fixtures__/xlsb/' + filename, import.meta.url);

for (const framework of FRAMEWORKS)
	test(`${framework}: reuse and add sheet links in an Excel Binary Workbook copy`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		await (
			await landingFileInput(page)
		).setInputFiles({
			name: filename,
			mimeType: 'application/vnd.ms-excel.sheet.binary.macroEnabled.12',
			buffer: await readFile(fixture),
		});
		await expect(grid(page)).toBeVisible();
		await expect.poll(() => editorProperty(page, 'fileName')).toBe(filename);
		const summary = sheetTabs(page).getByRole('tab', { name: 'Summary', exact: true });
		await summary.click();
		await expect(summary).toHaveAttribute('aria-selected', 'true');
		await goToCell(page, 'A2');
		await typeInActiveCell(page, '=ROUND(Jan!$B$3,2)');
		await goToCell(page, 'A2');
		await expect.poll(() => formulaBarValue(page)).toBe('=ROUND(Jan!$B$3,2)');
		await goToCell(page, 'A3');
		await typeInActiveCell(page, '=ROUND(Feb!$B$3,2)');
		await goToCell(page, 'A3');
		await expect.poll(() => formulaBarValue(page)).toBe('=ROUND(Feb!$B$3,2)');

		const waiting = page.waitForEvent('download');
		await editor(page).evaluate((node) => {
			void (node as unknown as { download(name: string): Promise<void> }).download('Verified.xlsb');
		});
		await page
			.getByRole('alertdialog', { name: 'Save As' })
			.getByRole('button', { name: 'Save', exact: true })
			.click();
		const download = await waiting;
		expect(download.suggestedFilename()).toBe('Verified.xlsb');
		const saved = await loadWorkbook(await readFile(await download.path()), {
			fileName: 'Verified.xlsb',
		});
		expect(saved.sheets[0]?.name).toBe('Summary');
		expect(saved.sheets[0]?.rows.get(1)?.get(0)).toMatchObject({
			formula: 'ROUND(Jan!$B$3,2)',
			value: 5,
		});
		expect(saved.sheets[0]?.rows.get(2)?.get(0)).toMatchObject({
			formula: 'ROUND(Feb!$B$3,2)',
			value: 6,
		});
		expect(errors).toEqual([]);
	});
