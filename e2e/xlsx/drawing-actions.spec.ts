import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import { readVbaProject, saveVbaProject } from 'ooxml-core/vba';
import {
	createEditSession,
	loadXlsx,
	loadXlsxChartEngine,
	pictureAnchorAt,
	saveXlsx,
} from 'ooxml-core/xlsx';
import { editor, FRAMEWORKS, grid, landingFileInput, openLanding, pageErrors } from './helpers';

async function workbook() {
	await loadXlsxChartEngine();
	const bytes = await readFile(
		new URL('../../src/core/vba/__fixtures__/vba-excel.xlsm', import.meta.url),
	);
	const read = await readVbaProject(bytes);
	if (read.status !== 'ok') throw new Error('Expected Excel project');
	for (const module of read.project.modules())
		read.project.setModuleCode(module.name, 'Option Explicit');
	read.project.setModuleCode(
		'Module1',
		`Public Sub MarkBox()
 Range("E2").Value2 = "Box"
End Sub
Public Sub MarkChart()
 Range("E2").Value2 = "Chart"
End Sub`,
	);
	const book = await loadXlsx((await saveVbaProject(bytes, read.project)).bytes);
	const edit = createEditSession(book);
	[
		['Category', 'Amount'],
		['West', '12'],
		['East', '8'],
	].forEach((row, r) => row.forEach((value, c) => edit.setCellInput(0, r, c, value)));
	const name = edit.createPivotTable(
		0,
		{ row: 0, col: 8 },
		{ source: 'A1:B3', rowField: 'Category', valueField: 'Amount', layout: 'compact' },
	);
	for (const [row, col] of [
		[5, 1],
		[8, 1],
		[11, 1],
	] as const)
		edit.addShape(0, pictureAnchorAt({ row, col }, 100, 48), {
			kind: 'preset',
			preset: 'rect',
			name: 'Box ' + row,
		});
	edit.assignDrawingMacro(0, 0, 'Module1.MarkBox');
	edit.groupDrawings(0, [0, 1], 'Inner');
	edit.groupDrawings(0, [0, 1], 'Outer');
	const chart = edit.addPivotChart(0, 0, name, pictureAnchorAt({ row: 5, col: 4 }, 360, 195));
	edit.assignDrawingMacro(0, chart, 'Module1.MarkChart');
	return Buffer.from(await saveXlsx(book));
}

for (const framework of FRAMEWORKS)
	test(`${framework}: run a grouped action and a PivotChart action without intercepting filters`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		await (
			await landingFileInput(page)
		).setInputFiles({
			name: 'Actions.xlsm',
			mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12',
			buffer: await workbook(),
		});
		await expect(grid(page)).toBeVisible();
		const host = editor(page);
		const action = (name: string) =>
			host.getByRole('button', { name: 'Run macro Module1.' + name, exact: true });
		const box = action('MarkBox');
		const chart = action('MarkChart');
		const value = () =>
			host.evaluate((node) => {
				const { workbook } = node as unknown as {
					workbook: { sheets: { rows: Map<number, Map<number, { value: unknown }>> }[] };
				};
				return workbook.sheets[0]!.rows.get(1)?.get(4)?.value ?? null;
			});
		await expect(box).toBeVisible();
		await expect(chart).toBeVisible();
		await box.click();
		expect(await value()).toBeNull();
		await host
			.locator('office-ui-vba-trust-bar')
			.getByRole('button', { name: 'Enable Content' })
			.click();
		await box.evaluate((node) => (node as HTMLButtonElement).click());
		await chart.click({ modifiers: ['Control'] });
		await expect(chart).toBeDisabled();
		expect(await value()).toBeNull();
		await box.click();
		await expect.poll(value).toBe('Box');
		await grid(page).click({ position: { x: 90, y: 40 } });
		await expect(chart).toBeEnabled();
		await host.locator('.xg-pivot-chart-buttons button').first().click();
		await expect(host.getByRole('dialog', { name: 'Filter PivotTable Field' })).toBeVisible();
		expect(await value()).toBe('Box');
		await page.keyboard.press('Escape');
		await chart.press('Enter');
		await expect.poll(value).toBe('Chart');
		expect(errors).toEqual([]);
	});
