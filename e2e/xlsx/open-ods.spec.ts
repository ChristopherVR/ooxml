import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import {
	editor,
	editorProperty,
	goToCell,
	formulaBarValue,
	grid,
	landingFileInput,
	openLanding,
	pageErrors,
	sheetTabs,
} from './helpers';

const fixture = new URL('../../src/core/xlsx/__fixtures__/ods/excel-features.ods', import.meta.url);

test('an .ods file opens through the landing file input and saves back as .ods', async ({
	page,
}) => {
	const errors = pageErrors(page);
	await openLanding(page);
	await (
		await landingFileInput(page)
	).setInputFiles({
		name: 'excel-features.ods',
		mimeType: 'application/vnd.oasis.opendocument.spreadsheet',
		buffer: await readFile(fixture),
	});
	await expect(grid(page)).toBeVisible();
	await expect(sheetTabs(page)).toContainText('Data');
	await expect(sheetTabs(page)).toContainText('Notes');
	await expect(grid(page)).toContainText('Item');
	await expect(grid(page)).toContainText('Plum');
	await goToCell(page, 'D2');
	expect(await formulaBarValue(page)).toBe('=B2*C2');
	expect(await editorProperty<string>(page, 'fileName')).toBe('excel-features.ods');

	// Saving keeps the OpenDocument package: a stored mimetype entry first, then content.xml.
	const head = await editor(page).evaluate(async (node) => {
		const bytes = await (
			node as unknown as { saveBytes(format: 'ods'): Promise<Uint8Array> }
		).saveBytes('ods');
		const text = new TextDecoder('latin1').decode(bytes.subarray(0, 200));
		return { zip: bytes[0] === 0x50 && bytes[1] === 0x4b, text };
	});
	expect(head.zip).toBe(true);
	expect(head.text).toContain('mimetypeapplication/vnd.oasis.opendocument.spreadsheet');
	expect(errors).toEqual([]);
});
