import { expect, test } from '@playwright/test';
import { loadXlsx, type FormControlObject, type UnsupportedDrawingObject } from 'ooxml-core/xlsx';
import { openFixture } from './fixture-files';
import { FRAMEWORKS, editor, pageErrors } from './helpers';

// excel-shape-effects.xlsx (generate-excel-shape-effects.ps1): shapes Excel 16 gave a glow, soft
// edges, an inner shadow and a reflection, and pattern, picture and path gradient fills.
// excel-shapes.xlsx (generate-excel-shapes.ps1): form controls, among them "Check Box 1".
const save = (host: ReturnType<typeof editor>) =>
	host.evaluate(async (element) => {
		const blob = await (element as unknown as { save(): Promise<Blob> }).save();
		return Array.from(new Uint8Array(await blob.arrayBuffer()));
	});

for (const framework of FRAMEWORKS) {
	test(`${framework}: draws shape effects and fills and applies Shape Effects picks`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await page.setViewportSize({ width: 1800, height: 900 });
		await openFixture(page, framework, 'excel-shape-effects.xlsx');
		const host = editor(page);
		const shape = (name: string) => host.locator(`.xg-shape[aria-label="${name}"]`).first();
		await expect(shape('Glow').locator('feMorphology[operator="dilate"]')).toHaveCount(1);
		await expect(shape('Soft').locator('feMorphology[operator="erode"]')).toHaveCount(1);
		await expect(shape('Reflection').locator('mask')).toHaveCount(1);
		await expect(shape('Pattern').locator('pattern[data-office-pattern]')).toHaveCount(1);
		await expect(shape('Picture').locator('image')).toHaveCount(1);
		await expect(shape('FromCenter').locator('clipPath')).not.toHaveCount(0);

		await shape('Pattern').click();
		await host.getByRole('tab', { name: 'Shape Format' }).click();
		await host.getByRole('button', { name: 'Shape Effects', exact: true }).click();
		await host.getByRole('menuitem', { name: 'Glow', exact: true }).click();
		await expect(shape('Pattern').locator('feMorphology[operator="dilate"]')).toHaveCount(1);
		const loaded = await loadXlsx(Buffer.from(await save(host)));
		const pattern = loaded.sheets[0]?.drawings.find(
			(d): d is UnsupportedDrawingObject => d.kind === 'unsupported' && d.shape?.name === 'Pattern',
		);
		expect(pattern?.shape?.effects?.map((e) => e.kind)).toContain('glow');
		expect(errors).toEqual([]);
	});

	test(`${framework}: a selected form control moves with the mouse`, async ({ page }) => {
		const errors = pageErrors(page);
		await openFixture(page, framework, 'excel-shapes.xlsx');
		const host = editor(page);
		const control = host.locator('.xg-formcontrol[data-control-type="checkbox"]').first();
		await expect(control).toBeVisible();
		await control.click({ modifiers: ['Control'], position: { x: 4, y: 4 } });
		const box = await control.boundingBox();
		if (!box) throw new Error('The check box has no box');
		await page.mouse.move(box.x + 4, box.y + 4);
		await page.mouse.down();
		await page.mouse.move(box.x + 124, box.y + 64, { steps: 4 });
		await page.mouse.up();
		await expect.poll(async () => (await control.boundingBox())?.x).toBeGreaterThan(box.x + 100);
		const loaded = await loadXlsx(Buffer.from(await save(host)));
		const moved = loaded.sheets[0]?.drawings.find(
			(d): d is FormControlObject => d.kind === 'formControl' && d.name === 'Check Box 1',
		);
		expect(moved?.anchor.from.col).toBeGreaterThan(0);
		// The VML anchor holds whole pixels: its cells match.
		expect(moved?.legacyAnchor?.from).toMatchObject({
			col: moved?.anchor.from.col,
			row: moved?.anchor.from.row,
		});
		expect(errors).toEqual([]);
	});
}
