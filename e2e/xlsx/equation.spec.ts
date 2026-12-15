import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import {
	createEditSession,
	createWorkbook,
	loadXlsx,
	pictureAnchorAt,
	saveXlsx,
	shapeEquationTargets,
} from 'ooxml-core/xlsx';
import { latexToOmmlXml } from 'ooxml-core/math';
import { editor, FRAMEWORKS, grid, newWorkbook, openLanding, pageErrors } from './helpers';

async function groupedEquations() {
	const book = createWorkbook();
	const edit = createEditSession(book);
	for (const [i, latex] of ['x^2', '\\frac{a}{b}'].entries())
		edit.addShape(0, pictureAnchorAt({ row: 3, col: 1 + 4 * i }, 160, 60), {
			kind: 'equation',
			name: `Equation ${i + 1}`,
			equation: { omml: latexToOmmlXml(latex, true)!, fallback: latex },
		});
	edit.addShape(0, pictureAnchorAt({ row: 9, col: 1 }, 100, 40), {
		kind: 'preset',
		preset: 'rect',
		name: 'Box',
	});
	edit.groupDrawings(0, [1, 2], 'Inner');
	edit.groupDrawings(0, [0, 1], 'Outer');
	return Buffer.from(await saveXlsx(book));
}

for (const framework of FRAMEWORKS)
	test(`${framework}: double-click and save a nested equation in place`, async ({ page }) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		await page.locator('#landing-file').setInputFiles({
			name: 'nested.xlsx',
			mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
			buffer: await groupedEquations(),
		});
		const host = editor(page);
		const inner = grid(page).locator('[data-equation-path="1.0"]');
		await expect(inner.locator('mfrac')).toBeVisible();
		await inner.dblclick();
		const source = host.locator('[data-dialog="equation"] textarea');
		await expect(source).toHaveValue(/frac/);
		await source.fill('\\sqrt{5}');
		await source.press('Control+Enter');
		await expect(inner.locator('msqrt')).toBeVisible();
		const saved = await host.evaluate(async (element) => {
			const blob = await (element as unknown as { save(): Promise<Blob> }).save();
			return Array.from(new Uint8Array(await blob.arrayBuffer()));
		});
		const drawing = (await loadXlsx(Uint8Array.from(saved))).sheets[0]?.drawings[0];
		if (drawing?.kind !== 'unsupported' || !drawing.shape) throw new Error('Missing group');
		expect(
			shapeEquationTargets(drawing.shape).map(({ equation, path }) => [path, equation.fallback]),
		).toEqual([
			[[0], 'x^2'],
			[[1, 0], '\\sqrt{5}'],
		]);
		expect(errors).toEqual([]);
	});

for (const framework of FRAMEWORKS)
	test(`${framework}: insert, edit and export an Office Math text box`, async ({ page }) => {
		await page.setViewportSize({ width: 1700, height: 900 });
		const errors = pageErrors(page);
		await newWorkbook(page, framework);
		const host = editor(page);
		await host.getByRole('tab', { name: 'Insert', exact: true }).click();
		async function clickEquation(name: string) {
			const symbols = host.getByRole('button', { name: 'Symbols', exact: true });
			const button = host.getByRole('button', { name, exact: true });
			if (!(await button.isVisible()) && (await symbols.isVisible())) await symbols.click();
			await button.click();
		}
		await clickEquation('Equation');
		const dialog = host.locator('[data-dialog="equation"]');
		const source = dialog.getByRole('textbox', { name: 'LaTeX equation', exact: true });
		await source.fill('\\frac{a');
		await expect(dialog.getByRole('button', { name: 'OK' })).toBeDisabled();
		await source.fill('\\frac{a}{b}');
		await expect(dialog.locator('mfrac')).toBeVisible();
		await source.press('Control+Enter');
		await expect(grid(page).locator('.xg-shape mfrac')).toBeVisible();
		await clickEquation('Edit Equation');
		await expect(source).toHaveValue(/frac/);
		await source.fill('\\sqrt{2}');
		await source.press('Control+Enter');
		await expect(grid(page).locator('.xg-shape msqrt')).toBeVisible();
		const save = page.waitForEvent('download');
		await host
			.locator('office-ui-title-bar')
			.getByRole('button', { name: 'Save', exact: true })
			.click();
		const path = await (await save).path();
		const book = await loadXlsx(await readFile(path!));
		const drawing = book.sheets[0]?.drawings[0];
		expect(
			drawing?.kind === 'unsupported' && drawing.shape?.equationParagraphs?.[0]?.[0],
		).toMatchObject({
			kind: 'equation',
			fallback: '\\sqrt{2}',
			omml: expect.stringContaining('<m:rad>'),
		});
		expect(errors).toEqual([]);
	});
