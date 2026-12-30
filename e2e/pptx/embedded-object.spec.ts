import { readFile } from 'node:fs/promises';

import { expect, test } from '@playwright/test';
import JSZip from 'jszip';

import {
	embeddedCells,
	lastOpenedFile,
	openedFiles,
	storeEdit,
	takeEmbeddedFiles,
	withFirstCell,
} from '../embedded-files';
import { savePptxViaBackstage } from './save-pptx';
import { fixture, loadDeck, ribbonTab, slideStage } from './support/deck';

test.use({ viewport: { width: 1600, height: 950 } });

test('creates a worksheet object, stores its edit as one undo step, and opens it again', async ({
	page,
}) => {
	await page.addInitScript(takeEmbeddedFiles);
	await loadDeck(page);
	const cells = async () =>
		embeddedCells(await readFile(await (await savePptxViaBackstage(page)).path()));
	await ribbonTab(page, 'Insert').click();
	await page
		.getByRole('button', { name: /^Object/u })
		.filter({ visible: true })
		.first()
		.click();
	const dialog = page.locator('office-ui-dialog[open]');
	await dialog.getByLabel('Object type').selectOption({ label: 'Excel Worksheet' });
	await dialog.getByRole('button', { name: 'Insert', exact: true }).click();

	// The new object opens at once.
	const opened = [{ fileName: 'Excel Worksheet.xlsx', editable: true }];
	await expect.poll(() => page.evaluate(openedFiles)).toEqual(opened);
	const empty = await page.evaluate(lastOpenedFile);
	await page.evaluate(storeEdit, await withFirstCell(empty, 'Hello'));
	expect(await cells()).toEqual(['Hello']);
	await page.getByRole('button', { name: /^Undo/u }).filter({ visible: true }).first().click();
	expect(await cells()).toEqual(['']);
	await page.getByRole('button', { name: /^Redo/u }).filter({ visible: true }).first().click();
	expect(await cells()).toEqual(['Hello']);

	// It is in the middle of the slide.
	await slideStage(page).dblclick();
	await expect.poll(() => page.evaluate(openedFiles)).toEqual([...opened, ...opened]);
});

test('saves both uses of a picture in the preview of an inserted presentation', async ({
	page,
}) => {
	// The host has no media of its own. Only the inserted object's preview is a PNG.
	await loadDeck(page, fixture('chart-data-fidelity.pptx'));
	await ribbonTab(page, 'Insert').click();
	await page
		.getByRole('button', { name: /^Object/u })
		.filter({ visible: true })
		.first()
		.click();
	const dialog = page.locator('office-ui-dialog[open]');
	await dialog.getByRole('tab', { name: 'Create from File' }).click();
	const source = fixture('accessibility-images.pptx');
	await dialog.locator('input[type=file]').setInputFiles(source);
	await dialog.getByRole('button', { name: 'Insert', exact: true }).click();
	await expect(dialog).toBeHidden();
	const saved = await JSZip.loadAsync(
		await readFile(await (await savePptxViaBackstage(page)).path()),
	);
	const presentations = saved.file(/^ppt\/embeddings\/.*\.pptx$/u);
	expect(presentations).toHaveLength(1);
	expect(await presentations[0]!.async('nodebuffer')).toEqual(await readFile(source));
	const previews = saved.file(/^ppt\/media\/.*\.png$/u);
	expect(previews).toHaveLength(1);

	// Each copy is orange on white. A placeholder is grey and contributes no orange pixels.
	const counts = await page.evaluate(
		async (png) => {
			const image = new Image();
			image.src = 'data:image/png;base64,' + png;
			await image.decode();
			const canvas = document.createElement('canvas');
			canvas.width = image.naturalWidth;
			canvas.height = image.naturalHeight;
			const ctx = canvas.getContext('2d')!;
			ctx.drawImage(image, 0, 0, 1280, 720);
			return [60, 320].map((x) => {
				const pixels = ctx.getImageData(x, 60, 200, 120).data;
				let orange = 0;
				for (let i = 0; i < pixels.length; i += 4)
					if (pixels[i]! > 210 && pixels[i + 1]! < 150 && pixels[i + 2]! < 90) orange++;
				return orange;
			});
		},
		await previews[0]!.async('base64'),
	);
	for (const count of counts) expect(count).toBeGreaterThan(5000);
});
