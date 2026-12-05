import { expect, test } from '@playwright/test';
import { loadXlsx } from 'ooxml-core/xlsx';
import { openFixture } from './fixture-files';
import { FRAMEWORKS, editor, pageErrors } from './helpers';

// excel-sheet-views.xlsx (generate-excel-sheet-views.ps1): sheet "Views" with an ActiveX command
// button and check box, a second window on the workbook and a named sheet view "Mine".
for (const framework of FRAMEWORKS)
	test(`${framework}: ActiveX controls show their picture and other views are kept`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openFixture(page, framework, 'excel-sheet-views.xlsx');
		const host = editor(page);
		const controls = host.locator('.xg-formcontrol[data-control-type="activex"]');
		await expect(controls).toHaveCount(2);
		await expect(controls.first().locator('image')).toHaveCount(1);
		await expect(controls.first()).toHaveAttribute('title', /do not run in this editor/);
		await expect(
			page.getByText(/ActiveX controls are drawn from their saved picture/),
		).toBeVisible();

		const saved = await host.evaluate(async (element) => {
			const blob = await (element as unknown as { save(): Promise<Blob> }).save();
			return Array.from(new Uint8Array(await blob.arrayBuffer()));
		});
		const book = await loadXlsx(Buffer.from(saved));
		expect(book.sheets[0]?.windowViews).toHaveLength(1);
		expect(book.sheets[0]?.namedSheetViews?.map((view) => view.name)).toEqual(['Mine']);
		expect(
			book.sheets[0]?.drawings.filter((d) => d.kind === 'formControl' && d.activeX),
		).toHaveLength(2);
		expect(errors).toEqual([]);
	});
