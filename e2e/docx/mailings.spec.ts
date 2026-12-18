import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import { newDocument, reopenDocument } from './helpers';

test('merge a local CSV through the ribbon, preview and print it, and reopen the download', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1600, height: 900 });
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const ribbon = editor.locator('office-ui-ribbon');
	const command = (name: string) => ribbon.getByRole('button', { name, exact: true });
	const modal = editor.locator('.dve-mailings-dialog');
	const button = (name: string) => modal.getByRole('button', { name, exact: true });
	await ribbon.getByRole('button', { name: 'File', exact: true }).click();
	await editor.getByRole('button', { name: 'Options', exact: true }).click();
	const options = editor.locator('office-ui-options-dialog');
	await options.getByRole('tab', { name: 'Data', exact: true }).click();
	await options.getByRole('combobox', { name: 'CSV field separator' }).selectOption(',');
	await options.getByRole('button', { name: 'OK', exact: true }).click();
	await ribbon.getByRole('tab', { name: 'Mailings' }).click();
	await expect(command('Preview Results')).toBeDisabled();
	await expect(command('Envelopes')).toBeEnabled();
	await command('Start Mail Merge').focus();
	await page.keyboard.press('Enter');
	await modal.getByRole('combobox', { name: 'Start Mail Merge' }).selectOption('formLetters');
	await button('OK').click();
	await expect(command('Start Mail Merge')).toBeFocused();
	await command('Select Recipients').click();
	await expect(button('Use host recipients')).toBeDisabled();
	const parser = page.waitForEvent('worker', (worker) =>
		worker.url().includes('mailings-recipient-worker'),
	);
	const chooser = page.waitForEvent('filechooser');
	await button('Choose a CSV, TSV, or XLSX file').click();
	await (
		await chooser
	).setFiles({
		name: 'recipients.csv',
		mimeType: 'text/csv',
		buffer: Buffer.from('Name,Group;status\nZoe,Current;A\nAna,Former;B\nCal,Current;A'),
	});
	await parser;
	await expect(command('Insert Merge Field')).toBeEnabled();
	await command('Edit Recipient List').click();
	await modal.getByRole('checkbox', { name: 'Include: Record 2' }).uncheck();
	await modal.getByRole('combobox', { name: 'Sort by' }).selectOption('Name');
	await button('OK').click();
	await command('Insert Merge Field').click();
	await button('OK').click();
	await expect(editor.locator('.ProseMirror')).toContainText('«Name»');
	await command('Highlight Merge Fields').click();
	await expect(command('Highlight Merge Fields')).toHaveAttribute('aria-pressed', 'true');

	const projection = editor.locator('[data-merge-projection]');
	await command('Preview Results').click();
	await expect(projection).toContainText('Cal');
	await expect(editor.locator('.ProseMirror')).toBeHidden();
	await command('Last recipient').click();
	await expect(projection).toContainText('Zoe');
	await command('Previous recipient').click();
	await expect(projection).toContainText('Cal');
	await command('Next recipient').click();
	await expect(projection).toContainText('Zoe');
	await command('First recipient').click();
	await expect(projection).toContainText('Cal');
	await command('Find Recipient').click();
	await modal.getByRole('textbox', { name: 'Search recipient values' }).fill('zoe');
	await button('Find next').click();
	await expect(projection).toContainText('Zoe');
	await command('Check for Errors').click();
	await expect(modal).toContainText('No merge errors found.');
	await page.keyboard.press('Escape');

	await page.evaluate(() => {
		window.print = () => {
			const host = document.querySelector('docx-editor');
			const pages = host?.shadowRoot?.querySelector('[data-merge-projection]');
			document.documentElement.dataset.printedMerge = pages?.textContent ?? '';
		};
	});
	await command('Finish & Merge').click();
	await expect(button('Send Email Messages')).toBeDisabled();
	await button('Print Documents').click();
	await expect(page.locator('html')).toHaveAttribute('data-printed-merge', /Cal.*Zoe/);
	await expect(projection).toContainText('Zoe');
	await command('Finish & Merge').click();
	const download = page.waitForEvent('download');
	await button('Edit Individual Documents').click();
	const file = await download;
	await command('Preview Results').click();
	await expect(editor.locator('.ProseMirror')).toContainText('«Name»');
	const path = await file.path();
	if (!path) throw new Error('The merge did not download a DOCX.');
	await reopenDocument(page, file.suggestedFilename(), await readFile(path));
	await expect(editor.locator('.ProseMirror')).toContainText('Cal');
	await expect(editor.locator('.ProseMirror')).toContainText('Zoe');
	await expect(editor.locator('.ProseMirror')).not.toContainText('«Name»');
	await expect(editor.locator('.ProseMirror')).not.toContainText('Ana');
});

test('reads the first XLSX sheet and uses cached values without calculating formulas', async ({
	page,
}) => {
	const zip = new JSZip();
	const spreadsheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
	const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
	zip.file(
		'xl/workbook.xml',
		`<workbook xmlns="${spreadsheet}" xmlns:r="${relationships}"><sheets><sheet name="Recipients" sheetId="1" r:id="rId1"/></sheets></workbook>`,
	);
	zip.file(
		'xl/_rels/workbook.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${relationships}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
	);
	zip.file(
		'xl/worksheets/sheet1.xml',
		`<worksheet xmlns="${spreadsheet}"><sheetData>
			<row r="1"><c r="A1" t="inlineStr"><is><t>Amount</t></is></c></row>
			<row r="2"><c r="A2"><f>40+2</f><v>71</v></c></row>
		</sheetData></worksheet>`,
	);
	await page.setViewportSize({ width: 1600, height: 900 });
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const ribbon = editor.locator('office-ui-ribbon');
	const dialog = editor.locator('.dve-mailings-dialog');
	await ribbon.getByRole('tab', { name: 'Mailings' }).click();
	await ribbon.getByRole('button', { name: 'Select Recipients' }).click();
	await dialog.locator('input[type=file]').setInputFiles({
		name: 'recipients.xlsx',
		mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		buffer: await zip.generateAsync({ type: 'nodebuffer' }),
	});
	await ribbon.getByRole('button', { name: 'Insert Merge Field' }).click();
	await dialog.getByRole('button', { name: 'OK' }).click();
	await ribbon.getByRole('button', { name: 'Preview Results' }).click();
	await expect(editor.locator('[data-merge-projection]')).toContainText('71');
});

test('creates labels, propagates NEXT and opens the finished label document', async ({ page }) => {
	await page.setViewportSize({ width: 1600, height: 900 });
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const ribbon = editor.locator('office-ui-ribbon');
	const command = (name: string) => ribbon.getByRole('button', { name, exact: true });
	const modal = editor.locator('.dve-mailings-dialog');
	const button = (name: string) => modal.getByRole('button', { name, exact: true });
	await ribbon.getByRole('tab', { name: 'Mailings' }).click();
	await expect(command('Update Labels')).toBeDisabled();
	await command('Start Mail Merge').click();
	await modal.getByRole('combobox', { name: 'Start Mail Merge' }).selectOption('mailingLabels');
	await button('OK').click();
	await modal.getByRole('searchbox', { name: 'Find a product number' }).fill('8163');
	// 8163 is the inkjet product with the 5163 layout; the catalogue lists it under 5163.
	await modal.getByRole('listbox', { name: 'Product number' }).selectOption('5163');
	await button('Create merge template').click();
	await expect(command('Update Labels')).toBeEnabled();
	await command('Select Recipients').click();
	await modal.locator('input[type=file]').setInputFiles({
		name: 'labels.csv',
		mimeType: 'text/csv',
		buffer: Buffer.from('FirstName,LastName\nAda,Lovelace\nBea,Brown'),
	});
	await command('Address Block').click();
	await button('OK').click();
	await command('Update Labels').click();
	await expect(editor.locator('.ProseMirror td').nth(2)).toContainText('«NEXT»«AddressBlock»');
	await command('Finish & Merge').click();
	const download = page.waitForEvent('download');
	await button('Edit Individual Documents').click();
	const file = await download;
	const path = await file.path();
	if (!path) throw new Error('The label merge did not download a DOCX.');
	await reopenDocument(page, file.suggestedFilename(), await readFile(path));
	await expect(editor.locator('.ProseMirror table')).toHaveCount(1);
	await expect(editor.locator('.ProseMirror td').first()).toContainText('Ada Lovelace');
	await expect(editor.locator('.ProseMirror td').nth(2)).toContainText('Bea Brown');
});

test('makes a custom label with New Label and starts a merge template from it', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1600, height: 900 });
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const ribbon = editor.locator('office-ui-ribbon');
	const command = (name: string) => ribbon.getByRole('button', { name, exact: true });
	const labels = editor.locator('.dve-mailings-dialog').first();
	const details = editor.locator('.dve-mailings-dialog').nth(1);
	await ribbon.getByRole('tab', { name: 'Mailings' }).click();
	await command('Start Mail Merge').click();
	await labels.getByRole('combobox', { name: 'Start Mail Merge' }).selectOption('mailingLabels');
	await labels.getByRole('button', { name: 'OK', exact: true }).click();
	await labels.getByRole('button', { name: 'New Label...' }).click();
	await expect(details.getByRole('img', { name: /Label preview/ })).toBeVisible();
	const ok = details.getByRole('button', { name: 'OK', exact: true });
	await details.getByRole('textbox', { name: 'Label name' }).fill('Jar tags');
	await details.getByRole('spinbutton', { name: 'Number across' }).fill('4');
	await expect(details.getByRole('alert')).toContainText('larger than the label page size');
	await expect(ok).toBeDisabled();
	await details.getByRole('spinbutton', { name: 'Number across' }).fill('2');
	await details.getByRole('spinbutton', { name: 'Number down' }).fill('4');
	await expect(ok).toBeEnabled();
	await ok.click();
	await expect(details).toHaveCount(0);
	await expect(labels.getByRole('combobox', { name: 'Label vendor' })).toHaveValue('Custom');
	await expect(labels.getByRole('listbox', { name: 'Product number' })).toHaveValue('Jar tags');
	await labels.getByRole('button', { name: 'Create merge template' }).click();
	await expect(editor.locator('.ProseMirror table tr')).toHaveCount(4);
	await expect(editor.locator('.ProseMirror table tr').first().locator('td')).toHaveCount(3);
	// Custom labels stay on this device for the next document.
	expect(
		await page.evaluate(() => JSON.parse(localStorage.getItem('ooxml.docx.customLabels') ?? '[]')),
	).toEqual([expect.objectContaining({ product: 'Jar tags', columns: 2, rows: 4 })]);
});

test('adds a Word envelope from the keyboard', async ({ page }) => {
	await page.setViewportSize({ width: 1600, height: 900 });
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const ribbon = editor.locator('office-ui-ribbon');
	const command = (name: string) => ribbon.getByRole('button', { name, exact: true });
	const modal = editor.locator('.dve-mailings-dialog');
	const button = (name: string) => modal.getByRole('button', { name, exact: true });
	await ribbon.getByRole('tab', { name: 'Mailings' }).click();
	await command('Envelopes').focus();
	await page.keyboard.press('Enter');
	await modal.getByRole('textbox', { name: 'Delivery address' }).fill('Ada\nLondon');
	await modal.getByRole('textbox', { name: 'Return address' }).fill('Sender');
	await button('OK').click();
	await expect(editor.locator('.ProseMirror')).toContainText('Sender');
	await expect(editor.locator('.ProseMirror')).toContainText('Ada');
});

test('previews the default Word greeting with the recipient title', async ({ page }) => {
	await page.setViewportSize({ width: 1600, height: 900 });
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const ribbon = editor.locator('office-ui-ribbon');
	const modal = editor.locator('.dve-mailings-dialog');
	await ribbon.getByRole('tab', { name: 'Mailings' }).click();
	await ribbon.getByRole('button', { name: 'Select Recipients' }).click();
	await modal.locator('input[type=file]').setInputFiles({
		name: 'greetings.csv',
		mimeType: 'text/csv',
		buffer: Buffer.from('CourtesyTitle,FirstName,LastName,Partner,Ending\nMs.,Ada,Lovelace,Al,Jr.'),
	});
	await ribbon.getByRole('button', { name: 'Match Fields' }).click();
	await modal.getByRole('combobox', { name: 'Partner nickname' }).selectOption('Partner');
	await modal.getByRole('combobox', { name: 'Partner name suffix' }).selectOption('Ending');
	await modal.getByRole('button', { name: 'OK' }).click();
	await ribbon.getByRole('button', { name: 'Match Fields' }).click();
	await expect(modal.getByRole('combobox', { name: 'Partner nickname' })).toHaveValue('Partner');
	await expect(modal.getByRole('combobox', { name: 'Partner name suffix' })).toHaveValue('Ending');
	await modal.getByRole('button', { name: 'Cancel' }).click();
	await ribbon.getByRole('button', { name: 'Greeting Line' }).click();
	await expect(modal.getByRole('textbox', { name: 'Greeting for missing names' })).toHaveValue(
		'Dear Sir or Madam,',
	);
	await modal.getByRole('button', { name: 'OK' }).click();
	await ribbon.getByRole('button', { name: 'Preview Results' }).click();
	await expect(editor.locator('[data-merge-projection]')).toContainText('Dear Ms. Lovelace,');
});

test('prepares a mailto draft with a live prompt answer', async ({ page }) => {
	await page.setViewportSize({ width: 1600, height: 900 });
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const ribbon = editor.locator('office-ui-ribbon');
	const command = (name: string) => ribbon.getByRole('button', { name, exact: true });
	const modal = editor.locator('.dve-mailings-dialog');
	const button = (name: string) => modal.getByRole('button', { name, exact: true });
	await ribbon.getByRole('tab', { name: 'Mailings' }).click();
	await command('Select Recipients').click();
	await modal.locator('input[type=file]').setInputFiles({
		name: 'email.csv',
		mimeType: 'text/csv',
		buffer: Buffer.from('Email\nada@example.test'),
	});
	await expect(command('Finish & Merge')).toBeEnabled();
	await command('Rules').click();
	await modal.getByRole('combobox', { name: 'Rule' }).selectOption('FILLIN');
	await modal.getByRole('textbox', { name: 'Prompt' }).fill('What should we say?');
	await modal.getByRole('textbox', { name: 'Default answer' }).fill('Default');
	await button('OK').click();
	await command('Finish & Merge').click();
	await button('Send Email Messages').click();
	await modal.getByRole('textbox', { name: 'Subject' }).fill('Update & news');
	await button('Prepare email drafts').click();
	await expect(modal.getByText('Record 1', { exact: true })).toBeVisible();
	const answer = modal.getByRole('textbox', { name: 'What should we say?' });
	await expect(answer).toBeFocused();
	await expect(answer).toHaveValue('Default');
	await answer.fill('Hi Ada!');
	await answer.press('Enter');
	await expect(modal.getByRole('link', { name: 'ada@example.test' })).toHaveAttribute(
		'href',
		'mailto:ada@example.test?subject=Update%20%26%20news&body=Hi%20Ada!',
	);
});

test('creates a single square label at the last position and reopens the downloaded sheet', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1600, height: 900 });
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const ribbon = editor.locator('office-ui-ribbon');
	await ribbon.getByRole('tab', { name: 'Mailings' }).click();
	await ribbon.getByRole('button', { name: 'Labels', exact: true }).click();
	const dialog = editor.locator('.dve-mailings-dialog');
	await dialog.getByRole('combobox', { name: 'Label vendor' }).selectOption('Online Labels');
	await dialog.getByRole('searchbox', { name: 'Find a product number' }).fill('OL2679');
	await expect(dialog.getByRole('listbox', { name: 'Product number' })).toHaveValue('OL2679');
	await dialog.getByRole('textbox', { name: 'Label text' }).fill('Last square');
	await dialog.getByRole('combobox', { name: 'Label output' }).selectOption('single');
	await dialog.getByRole('spinbutton', { name: 'Label row' }).fill('4');
	await dialog.getByRole('spinbutton', { name: 'Label column' }).fill('3');
	const download = page.waitForEvent('download');
	await dialog.getByRole('button', { name: 'New Document' }).click();
	const file = await download;
	const path = await file.path();
	if (!path) throw new Error('Missing label document download.');
	await reopenDocument(page, file.suggestedFilename(), await readFile(path));
	const rows = editor.locator('.ProseMirror table tr');
	await expect(rows).toHaveCount(7);
	await expect(rows.last().locator('td')).toHaveCount(5);
	await expect(rows.last().locator('td').last()).toHaveText('Last square');
	await expect(editor.locator('.ProseMirror td', { hasText: 'Last square' })).toHaveCount(1);
});
