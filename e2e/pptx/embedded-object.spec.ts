import { readFile } from 'node:fs/promises';

import { expect, test } from '@playwright/test';

import {
	embeddedCells,
	lastOpenedFile,
	openedFiles,
	storeEdit,
	takeEmbeddedFiles,
	withFirstCell,
} from '../embedded-files';
import { savePptxViaBackstage } from './save-pptx';
import { loadDeck, ribbonTab, slideStage } from './support/deck';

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
