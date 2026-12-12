import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import { createWorkbook, loadXlsx, saveXlsx } from 'ooxml-core/xlsx';
import {
	editor,
	FRAMEWORKS,
	grid,
	landingFileInput,
	openLanding,
	typeInActiveCell,
} from './helpers';

for (const framework of FRAMEWORKS)
	test(`${framework}: save an edited add-in without converting it to a workbook`, async ({
		page,
	}) => {
		const zip = await JSZip.loadAsync(await saveXlsx(createWorkbook()));
		const types = await zip.file('[Content_Types].xml')!.async('string');
		zip.file(
			'[Content_Types].xml',
			types.replace(
				'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
				'application/vnd.ms-excel.addin.macroEnabled.main+xml',
			),
		);
		await openLanding(page, framework);
		await (
			await landingFileInput(page)
		).setInputFiles({
			name: 'Tools.xlam',
			mimeType: 'application/vnd.ms-excel.addin.macroEnabled.12',
			buffer: await zip.generateAsync({ type: 'nodebuffer' }),
		});
		await expect(grid(page)).toBeVisible();
		await typeInActiveCell(page, 'Updated');
		const save = page.waitForEvent('download');
		await editor(page)
			.locator('office-ui-title-bar')
			.getByRole('button', { name: 'Save', exact: true })
			.click();
		const file = await save;
		expect(file.suggestedFilename()).toBe('Tools.xlam');
		const book = await loadXlsx(await readFile(await file.path()));
		expect(book.format).toBe('xlam');
		expect(book.sheets[0]?.rows.get(0)?.get(0)?.value).toBe('Updated');
	});
