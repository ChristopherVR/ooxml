import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { openPdf } from 'ooxml-core/pdf';
import { loadXlsx } from 'ooxml-core/xlsx';
import { exportXlsxPdf } from 'ooxml-core/xlsx/pdf-export';
import { editor, grid, newWorkbook } from './helpers';

// A workbook Excel saved with rich-text cells and header and footer pictures
// (src/core/xlsx/__fixtures__/generate-excel-rich-print.ps1). The grid paints each run in its
// own font, and the workbook the editor saves exports to PDF with the runs and the pictures.
const fixture = () =>
	readFile(new URL('../../src/core/xlsx/__fixtures__/excel-rich-print.xlsx', import.meta.url));

test('rich text runs and header pictures survive the editor into the PDF export', async ({
	page,
}) => {
	await newWorkbook(page);
	await editor(page).evaluate(
		(node, bytes) =>
			(node as unknown as { load(bytes: Uint8Array, name: string): Promise<void> }).load(
				new Uint8Array(bytes),
				'excel-rich-print.xlsx',
			),
		[...(await fixture())],
	);
	// A2's cell font is underlined; only its first run (no run properties) shows it, as in Excel.
	const run = (text: string) => grid(page).locator('.xg-tx > span', { hasText: text }).first();
	await expect(run('under')).toHaveCSS('text-decoration-line', 'underline');
	await expect(run('strike')).toHaveCSS('text-decoration-line', 'line-through');
	await expect(run('Cambria')).toHaveCSS('text-decoration-line', 'none');
	// A decoration on the cell box would propagate to every run whatever their own style says.
	await expect(run('Cambria').locator('xpath=../..')).toHaveCSS('text-decoration-line', 'none');
	await expect(run('Cambria')).toHaveCSS('font-family', /^"?Cambria/u);
	await expect(run('red')).toHaveCSS('color', 'rgb(255, 0, 0)');

	const saved = await editor(page).evaluate(async (node) => [
		...new Uint8Array(
			await (await (node as unknown as { save(): Promise<Blob> }).save()).arrayBuffer(),
		),
	]);
	const { bytes, report } = await exportXlsxPdf(await loadXlsx(new Uint8Array(saved)));
	expect(report.notes.join('\n')).not.toMatch(/Rich cell text|picture was left out/u);
	const { spans, images } = await (await openPdf(bytes)).page(0);
	const span = (text: string) => spans.find((candidate) => candidate.text === text);
	expect(span('red ')?.color).toBe('#ff0000');
	expect(span('big')?.fontSize).toBeCloseTo(18);
	expect(span(' Cambria')?.font.serif).toBe(true);
	expect(spans.filter(({ text }) => text === '2').map(({ fontSize }) => fontSize)).toEqual([
		expect.closeTo(7.33, 1),
		expect.closeTo(7.33, 1),
	]);
	// Excel prints the left header, centre header and right footer pictures.
	expect(images).toHaveLength(3);
	const left = images.find(({ x }) => Math.abs(x - 50.4) < 0.1);
	expect(left?.width).toBeCloseTo(73.8, 1);
	expect(left?.height).toBeCloseTo(37.8, 1);
});
