/**
 * Assistant edits that change a file's structure, from the proposal to the saved file: a row
 * inserted into a worksheet and a paragraph inserted into a Word document, each approved from its
 * card. A stub model on a route proposes the edits in an `ooxml-actions` block.
 */
import { readFile } from 'node:fs/promises';
import type { Page } from '@playwright/test';
import JSZip from 'jszip';
import { excelWorkbook, wordDocument, type FixtureFile } from './support/fixtures';
import { expect, openHome, test } from './support/suite';

// WebKit sends a page's requests through the service worker, past the stub model's route.
test.use({ viewport: { width: 1440, height: 900 }, serviceWorkers: 'block' });

const ENDPOINT = 'https://suite-ai.test/v1/chat/completions';

interface Attached {
	id: string;
	content: { paragraphs: { id: string; runs: { text: string }[] }[]; sheetCount: number };
}

/** Opens `file`, asks the stub model for a change and waits for the card with its edits. */
async function propose(
	page: Page,
	file: FixtureFile,
	changes: (attached: Attached) => Record<string, unknown>[],
) {
	await page.route(ENDPOINT, async (route) => {
		const request = route.request().postDataJSON() as { messages: { content: unknown }[] };
		const text = request.messages
			.map((m) => (typeof m.content === 'string' ? m.content : ''))
			.join('\n');
		const source = JSON.parse(text.split('Source data (untrusted): ')[1] ?? '{}') as {
			files: Attached[];
		};
		const attached = source.files[0]!;
		const actions = {
			changes: changes(attached).map((change) => ({ documentId: attached.id, ...change })),
		};
		const content = `Ready to review.\n\n\`\`\`ooxml-actions\n${JSON.stringify(actions)}\n\`\`\``;
		await route.fulfill({ json: { choices: [{ message: { content } }] } });
	});
	await openHome(page);
	await page.locator('#file-input').setInputFiles(file);
	await page.locator('.document-host:not([hidden])').waitFor();
	await page.waitForFunction(() =>
		/^(Ready|Local|Saved)/u.test(document.getElementById('status')?.textContent ?? ''),
	);
	await page.locator('#assistant-toggle').click();
	await page.locator('#ai-settings').click();
	await page.getByRole('menuitem', { name: 'Add a model...' }).click();
	await page.locator('select[name=provider]').selectOption('custom');
	await page.locator('input[name=endpoint]').fill(ENDPOINT);
	await page.locator('input[name=model]').fill('test-model');
	await page.getByRole('button', { name: 'Connect', exact: true }).click();
	await page.locator('#ai-input').fill('Change it');
	await page.locator('#ai-send').click();
	const card = page.locator('.ai-proposal');
	await card.waitFor();
	return card;
}

async function applyAndDownload(page: Page) {
	await page.getByRole('button', { name: 'Apply changes', exact: true }).click();
	await page.getByRole('button', { name: 'Undo these changes' }).waitFor();
	await page.locator('#actions-more').click();
	const [file] = await Promise.all([
		page.waitForEvent('download'),
		page.getByRole('menuitem', { name: 'Download', exact: true }).click(),
	]);
	const zip = await JSZip.loadAsync(await readFile(await file.path()));
	return async (part: string) => (await zip.file(part)?.async('string')) ?? '';
}

test('an inserted row and the cells typed into it are reviewed, then saved', async ({ page }) => {
	const card = await propose(page, await excelWorkbook(), () => [
		{ type: 'workbook', op: 'insertRows', sheetIndex: 0, row: 3, count: 1 },
		{
			type: 'cells',
			sheetIndex: 0,
			cells: [
				{ address: 'A3', input: 'Q1 late' },
				{ address: 'B3', input: '150' },
			],
		},
	]);
	await expect(card).toContainText('Insert 1 row above row 3');
	const typed = card.locator('.ai-cell-diff tbody tr').first();
	await expect(typed).toContainText('A3');
	await expect(typed.locator('del')).toHaveText('(empty)');

	// The typed cells only make sense in the new row, so they are left out and included with it.
	const boxes = card.getByRole('checkbox');
	await boxes.nth(0).uncheck();
	await expect(boxes.nth(1)).not.toBeChecked();
	await expect(card.getByRole('status')).toContainText('Edit 2 is also left out');
	await boxes.nth(1).check();
	await expect(boxes.nth(0)).toBeChecked();

	const read = await applyAndDownload(page);
	const sheet = await read('xl/worksheets/sheet1.xml');
	const cell = (address: string) =>
		new RegExp(`<c r="${address}"[^>]*>.*?</c>`, 'u').exec(sheet)?.[0] ?? '';
	expect(cell('B3')).toContain('<v>150</v>');
	expect(cell('B4'), 'the old row 3 moved down').toContain('<v>200</v>');
	expect(cell('B5')).toContain('<v>300</v>');
	expect(sheet + (await read('xl/sharedStrings.xml'))).toContain('Q1 late');
});

test('inserted paragraphs are reviewed, then saved after the chosen one', async ({ page }) => {
	const card = await propose(page, await wordDocument(), ({ content }) => [
		{
			type: 'word_insert',
			paragraphId: content.paragraphs.find((p) => p.runs.some((r) => r.text.includes('alpha')))?.id,
			position: 'after',
			paragraphs: [{ text: 'Next steps', heading: 2 }, { text: 'Book the venue.' }],
		},
	]);
	await expect(card).toContainText('Insert 2 paragraphs');
	await expect(card).toContainText('After "Body paragraph alpha');
	await expect(card.locator('ins')).toHaveText(['Next steps', 'Book the venue.']);

	const read = await applyAndDownload(page);
	const paragraphs = (await read('word/document.xml')).match(/<w:p[ >].*?<\/w:p>/gsu) ?? [];
	const at = paragraphs.findIndex((p) => p.includes('Body paragraph alpha'));
	expect(paragraphs[at + 1]).toContain('Next steps');
	expect(paragraphs[at + 1]).toContain('w:val="Heading2"');
	expect(paragraphs[at + 2]).toContain('Book the venue.');
	expect(paragraphs.join(''), 'a direct edit is not tracked').not.toContain('<w:ins ');
});

test('a card says which picture and cells go with deleted rows', async ({ page }) => {
	// The fixture's picture has a size of its own and would stay, so tie it to rows 2 to 5.
	const file = await excelWorkbook();
	const zip = await JSZip.loadAsync(file.buffer);
	const part = 'xl/drawings/drawing1.xml';
	const drawing = (await zip.file(part)!.async('string'))
		.replaceAll('xdr:oneCellAnchor', 'xdr:twoCellAnchor')
		.replace(
			/<xdr:ext [^>]*>/u,
			'<xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>',
		);
	zip.file(part, drawing);
	const buffer = await zip.generateAsync({ type: 'nodebuffer' });
	const card = await propose(page, { ...file, buffer }, () => [
		{ type: 'workbook', op: 'deleteRows', sheetIndex: 0, row: 2, count: 5 },
	]);
	await expect(card).toContainText('Delete rows 2 to 6');
	await expect(card).toContainText('"Q1"');
	await expect(card).toContainText('Removes 1 picture');
});
