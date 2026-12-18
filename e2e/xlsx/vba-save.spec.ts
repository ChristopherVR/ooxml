import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import { readVbaProject, saveVbaProject } from 'ooxml-core/vba';
import { loadXlsx, styleAt } from 'ooxml-core/xlsx';
import {
	editor,
	editorProperty,
	FRAMEWORKS,
	grid,
	landingFileInput,
	openLanding,
	pageErrors,
} from './helpers';

async function saveBook() {
	const bytes = await readFile(
		new URL('../../src/core/vba/__fixtures__/vba-excel.xlsm', import.meta.url),
	);
	const read = await readVbaProject(bytes);
	if (read.status !== 'ok') throw new Error('Expected Excel project');
	for (const module of read.project.modules())
		read.project.setModuleCode(module.name, 'Option Explicit');
	read.project.setModuleCode(
		'ThisWorkbook',
		`Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
If Range("E2").Value2 <> "Reviewed" Then
 Range("E2").Value2 = "Reviewed"
 Cancel = True
 Else
 Range("F2").Value2 = "In file"
 Range("H2").Value2 = WorksheetFunction.Round(2.345, 2)
 Range("H2").Interior.Pattern = xlPatternLightUp
End If
End Sub
Private Sub Workbook_AfterSave(ByVal Success As Boolean)
If Success Then Range("G2").Value2 = "After"
End Sub`,
	);
	return Buffer.from((await saveVbaProject(bytes, read.project)).bytes);
}

for (const framework of FRAMEWORKS)
	test(`${framework}: Excel saves only after consented workbook validation and retains later edits`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		await (
			await landingFileInput(page)
		).setInputFiles({
			name: 'Review.xlsm',
			mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12',
			buffer: await saveBook(),
		});
		await expect(grid(page)).toBeVisible();
		const host = editor(page);
		const save = host
			.locator('office-ui-title-bar')
			.getByRole('button', { name: 'Save', exact: true });
		const cells = () =>
			host.evaluate((node) => {
				const { workbook } = node as unknown as {
					workbook: { sheets: { rows: Map<number, Map<number, { value: unknown }>> }[] };
				};
				const row = workbook.sheets[0]!.rows.get(1);
				return [4, 5, 6].map((c) => row?.get(c)?.value ?? null);
			});
		const downloads: string[] = [];
		page.on('download', (file) => downloads.push(file.suggestedFilename()));
		await host
			.locator('office-ui-vba-trust-bar')
			.getByRole('button', { name: 'Enable Content' })
			.click();
		await save.click();
		await expect.poll(cells).toEqual(['Reviewed', null, null]);
		expect(downloads).toEqual([]);
		const ready = page.waitForEvent('download');
		await save.click();
		const file = await ready;
		const bytes = await readFile(await file.path());
		const book = await loadXlsx(bytes);
		const row = book.sheets[0]!.rows.get(1);
		expect(row?.get(4)?.value).toBe('Reviewed');
		expect(row?.get(5)?.value).toBe('In file');
		expect(row?.get(6)?.value).toBeUndefined();
		expect(row?.get(7)?.value).toBe(2.35);
		expect(styleAt(book, row?.get(7)?.styleId).fill).toMatchObject({ pattern: 'lightUp' });
		expect((await readVbaProject(bytes)).status).toBe('ok');
		await expect.poll(cells).toEqual(['Reviewed', 'In file', 'After']);
		expect(await editorProperty<boolean>(page, 'dirty')).toBe(true);
		expect(downloads).toEqual(['Review.xlsm']);
		expect(errors).toEqual([]);
	});
