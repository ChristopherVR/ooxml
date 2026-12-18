import { expect, test } from '@playwright/test';
import {
	clickRibbonControl,
	editor,
	grid,
	landingFileInput,
	newWorkbook,
	openLanding,
	ribbon,
	typeInActiveCell,
} from './helpers';

test('Fill Down and Fill Right copy weekday text rather than generating a series', async ({
	page,
}) => {
	await newWorkbook(page);
	await typeInActiveCell(page, 'Monday');
	await editor(page).evaluate((node) =>
		(node as unknown as { select(ref: string): void }).select('A1:A3'),
	);
	await grid(page).focus();
	await page.keyboard.press('Control+D');
	const values = () =>
		editor(page).evaluate((node) => {
			const sheet = (
				node as unknown as {
					workbook: { sheets: { rows: Map<number, Map<number, { value: unknown }>> }[] };
				}
			).workbook.sheets[0]!;
			return [
				sheet.rows.get(1)?.get(0)?.value ?? null,
				sheet.rows.get(2)?.get(0)?.value ?? null,
				sheet.rows.get(0)?.get(1)?.value ?? null,
				sheet.rows.get(0)?.get(2)?.value ?? null,
			];
		});
	await expect.poll(values).toEqual(['Monday', 'Monday', null, null]);
	await page.keyboard.press('Control+Z');
	await expect.poll(values).toEqual([null, null, null, null]);
	await page.keyboard.press('Control+Y');
	await expect.poll(values).toEqual(['Monday', 'Monday', null, null]);
	await editor(page).evaluate((node) =>
		(node as unknown as { select(ref: string): void }).select('A1:C1'),
	);
	await grid(page).focus();
	await page.keyboard.press('Control+R');
	await expect.poll(values).toEqual(['Monday', 'Monday', 'Monday', 'Monday']);
});

test('ribbon Fill Up copies weekdays and supports undo', async ({ page }) => {
	await page.setViewportSize({ width: 1600, height: 900 });
	await newWorkbook(page);
	await editor(page).evaluate((node) =>
		(node as unknown as { select(ref: string): void }).select('A3'),
	);
	await typeInActiveCell(page, 'Monday');
	await editor(page).evaluate((node) =>
		(node as unknown as { select(ref: string): void }).select('A1:A3'),
	);
	await clickRibbonControl(
		page,
		ribbon(page).getByRole('button', { name: 'Fill', exact: true, includeHidden: true }),
	);
	await editor(page).getByRole('menuitem', { name: 'Up', exact: true }).click();
	const values = () =>
		editor(page).evaluate((node) => {
			const sheet = (
				node as unknown as {
					workbook: { sheets: { rows: Map<number, Map<number, { value: unknown }>> }[] };
				}
			).workbook.sheets[0]!;
			return [0, 1, 2].map((row) => sheet.rows.get(row)?.get(0)?.value ?? null);
		});
	await expect.poll(values).toEqual(['Monday', 'Monday', 'Monday']);
	await grid(page).locator('textarea').focus();
	await page.keyboard.press('Control+Z');
	await expect.poll(values).toEqual([null, null, 'Monday']);
});

for (const [framework, kind, seeds, fitted] of [
	['vanilla', 'Linear', ['1', '2', '6'], [0.5, 3, 5.5, 8, 10.5]],
	['react', 'Growth', ['2', '6', '18'], [2, 6, 18, 54, 162]],
] as const) {
	test(`${framework}: fits a ${kind} trend through Home > Fill > Series and saves the result`, async ({
		page,
	}) => {
		await page.setViewportSize({ width: 1600, height: 900 });
		await newWorkbook(page, framework);
		const host = editor(page);
		for (const seed of seeds) await typeInActiveCell(page, seed);
		await host.evaluate((node) =>
			(node as unknown as { select(ref: string): void }).select('A1:A5'),
		);
		await clickRibbonControl(
			page,
			ribbon(page).getByRole('button', { name: 'Fill', exact: true, includeHidden: true }),
		);
		await host.getByRole('menuitem', { name: 'Series...', exact: true }).click();
		const dialog = host.locator('[data-dialog="fill-series"]');
		await dialog.getByRole('radio', { name: kind, exact: true }).check();
		await dialog.getByRole('checkbox', { name: 'Trend', exact: true }).check();
		await expect(dialog.getByRole('textbox', { name: 'Step value:' })).toBeDisabled();
		await dialog.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(dialog).toBeHidden();
		const values = () =>
			host.evaluate((node) => {
				const sheet = (
					node as unknown as {
						workbook: { sheets: { rows: Map<number, Map<number, { value: unknown }>> }[] };
					}
				).workbook.sheets[0]!;
				return [0, 1, 2, 3, 4].map((row) => sheet.rows.get(row)?.get(0)?.value ?? null);
			});
		await expect.poll(values).toEqual(fitted);
		await grid(page).focus();
		await page.keyboard.press('Control+Z');
		await expect.poll(values).toEqual([...seeds.map(Number), null, null]);
		await page.keyboard.press('Control+Y');
		await expect.poll(values).toEqual(fitted);

		const waiting = page.waitForEvent('download');
		await host.evaluate((node) =>
			(node as unknown as { download(name: string): Promise<void> }).download('trend.xlsx'),
		);
		const path = await (await waiting).path();
		await openLanding(page, framework);
		await (await landingFileInput(page)).setInputFiles(path);
		await expect(grid(page)).toBeVisible();
		await expect.poll(values).toEqual(fitted);
	});
}
