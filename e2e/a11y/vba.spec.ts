import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import { SUITE } from './support/contracts';
import { expect, openHome, openSurface, test, type Product } from './support/suite';

const FIXTURES = [
	['xlsx', 'vba-excel.xlsm'],
	['docx', 'vba-word.docm'],
	['pptx', 'vba-powerpoint.pptm'],
	['vsdx', 'vba-visio.vsdm'],
] as const satisfies readonly (readonly [Product, string])[];

const officeStatements: Record<(typeof FIXTURES)[number][0], readonly string[]> = {
	xlsx: [
		'Dim values(1 To 2, 1 To 2) As Variant',
		'values(1, 1) = 42: values(2, 1) = 43',
		'values(1, 2) = 44: values(2, 2) = 45',
		'Range("A20:B21").Value2 = values',
		'MsgBox "Cell values: " & Cells(20, 1).Value2 & ", " & Cells(21, 2).Value2',
	],
	docx: [
		'ActiveDocument.Range(0, 0).Text = "VBA wrote this."',
		'MsgBox Left(ActiveDocument.Paragraphs(1).Range.Text, 15)',
	],
	pptx: [
		'Dim slideId As Long',
		'slideId = ActivePresentation.Slides(1).SlideID',
		'MsgBox "Slide ID: " & ActivePresentation.Slides.FindBySlideID(slideId).SlideID',
	],
	vsdx: ['MsgBox "Page count: " & ActiveDocument.Pages.Count'],
};
const messages: Record<(typeof FIXTURES)[number][0], RegExp> = {
	xlsx: /^Cell values: 42, 45$/u,
	docx: /^VBA wrote this\.$/u,
	pptx: /^Slide ID: [1-9][0-9]*$/u,
	vsdx: /^Page count: [1-9][0-9]*$/u,
};

const edited = [
	'Public Sub Hello()',
	'    Debug.Print "VBA saved and run"',
	'    MsgBox "Hello from VBA"',
	'End Sub',
	'',
].join('\n');

test.use({ viewport: { width: 1440, height: 900 } });

for (const [product, fileName] of FIXTURES) {
	test(`${SUITE[product].title} enables, runs and saves an edited macro`, async ({
		page,
	}, info) => {
		await openHome(page);
		const fixture = fileURLToPath(
			new URL(`../../src/core/vba/__fixtures__/${fileName}`, import.meta.url),
		);
		await page.locator('#file-input').setInputFiles(fixture);
		const host = page.locator('.document-host:not([hidden])');
		const trust = host.locator('office-ui-vba-trust-bar');
		const enable = trust.getByRole('button', { name: 'Enable Content' });
		await expect(enable).toBeVisible();
		const document = SUITE[product];
		if (product === 'pptx') {
			await host.getByRole('tab', { name: 'View', exact: true }).click();
			await host.getByRole('button', { name: 'Macros', exact: true }).click();
		} else {
			await document.focusDocument(page);
			await page.keyboard.press('Alt+F8');
		}
		const macros = host.locator('office-ui-vba-macros-dialog');
		const hello = macros.getByRole('option', { name: /Hello/ });
		await expect(hello).toBeVisible();
		await hello.click();
		await expect(macros.getByRole('button', { name: 'Run', exact: true })).toHaveAttribute(
			'aria-disabled',
			'true',
		);
		await expect(macros.getByRole('button', { name: 'Enable Content' })).toBeVisible();
		await page.keyboard.press('Escape');
		await document.focusDocument(page);
		await page.keyboard.press('Alt+F11');
		const editor = host.locator('office-ui-vba-editor');
		const code = editor.getByRole('textbox', { name: 'Module1 (Code)' });
		const source = edited.replace(
			'    MsgBox "Hello from VBA"',
			officeStatements[product].map((statement) => '    ' + statement).join('\n'),
		);
		await code.fill(source);
		await code.press('Control+Home');
		await code.press('ArrowDown');
		const editorTrust = editor.locator('office-ui-vba-trust-bar');
		const editorEnable = editorTrust.getByRole('button', { name: 'Enable Content' });
		const runSub = editor.getByRole('button', { name: 'Run Sub', exact: true });
		await expect(editorEnable).toBeVisible();
		await editorTrust.getByRole('button', { name: 'Dismiss macro warning' }).click();
		await expect(editorEnable).toHaveCount(0);
		await runSub.click();
		await expect(editorEnable).toBeFocused();
		await code.press('F5');
		await expect(editorEnable).toBeFocused();
		await expect(editor.getByRole('log')).toBeEmpty();
		if (product === 'xlsx')
			await page.screenshot({ path: info.outputPath('vba-editor-consent.png') });
		await editorEnable.click();
		await expect(trust).toHaveCount(0);
		await expect(runSub).toBeEnabled();
		await expect(editor.getByRole('log')).toBeEmpty();
		await runSub.click();
		const message = host.locator('office-ui-vba-msgbox');
		await expect(message.getByText(messages[product])).toBeVisible();
		await message.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(editor.getByRole('log')).toContainText('VBA saved and run');
		await expect(code).toBeEditable();
		if (product === 'xlsx') await page.screenshot({ path: info.outputPath('vba-editor.png') });
		await editor.getByRole('button', { name: 'Close', exact: true }).press('Enter');
		await expect(editor).toHaveCount(0);
		await document.focusDocument(page);
		await page.keyboard.press('Control+s');
		await expect(page.locator('footer.statusbar #status')).toHaveText('Saved to this device');
		await page.locator('#actions-more').click();
		const [download] = await Promise.all([
			page.waitForEvent('download'),
			page
				.locator('#actions-menu [role="menuitem"]')
				.filter({ hasText: /^Download$/u })
				.first()
				.click(),
		]);
		expect(download.suggestedFilename()).toMatch(
			new RegExp(`\\.${fileName.split('.').at(-1)}$`, 'u'),
		);
		const saved = await readFile(await download.path());
		if (product === 'xlsx') {
			const workbook = await JSZip.loadAsync(saved);
			const sheet = await workbook.file('xl/worksheets/sheet1.xml')?.async('string');
			expect(sheet).toMatch(/<c\b[^>]*\br="A20"[^>]*>\s*<v>42<\/v>/u);
			expect(sheet).toMatch(/<c\b[^>]*\br="B21"[^>]*>\s*<v>45<\/v>/u);
		}
		if (product === 'docx') {
			const word = await JSZip.loadAsync(saved);
			expect(await word.file('word/document.xml')?.async('string')).toContain('VBA wrote this.');
		}
		await page.locator('#file-input').setInputFiles({
			name: `Edited ${fileName}`,
			mimeType: 'application/octet-stream',
			buffer: saved,
		});
		await expect(enable).toBeVisible();
		await enable.focus();
		await page.keyboard.press('Alt+F11');
		await expect(code).toHaveValue(source);
	});
}

test('Excel asks before saving a newly added macro project as XLSM', async ({ page }) => {
	await openSurface(page, 'xlsx');
	await SUITE.xlsx.focusDocument(page);
	await page.keyboard.press('Alt+F11');
	const editor = page.locator('office-ui-vba-editor');
	await editor.getByRole('button', { name: 'Insert: Module', exact: true }).click();
	await editor.getByRole('textbox', { name: 'Module1 (Code)' }).fill(edited);
	await editor.getByRole('button', { name: 'Close', exact: true }).press('Enter');
	await page
		.getByRole('toolbar', { name: 'Quick access' })
		.getByRole('button', { name: 'Save' })
		.click();
	const confirmation = page.getByRole('alertdialog', { name: 'Keep the macros?' });
	await expect(confirmation).toBeVisible();
	await confirmation.getByRole('button', { name: 'Yes', exact: true }).click();
	await expect(page.locator('footer.statusbar #status')).toHaveText('Saved to this device');
	await expect(
		page.getByRole('tab', { selected: true, name: /Accessible sales\.xlsm/u }),
	).toBeVisible();
});

test('PowerPoint shows macro consent even when a macro-enabled file has the PPTX suffix', async ({
	page,
}) => {
	await openHome(page);
	const fixture = new URL('../../src/core/vba/__fixtures__/vba-powerpoint.pptm', import.meta.url);
	await page.locator('#file-input').setInputFiles({
		name: 'Presentation.pptx',
		mimeType: 'application/octet-stream',
		buffer: await readFile(fixture),
	});
	const trust = page.locator('office-ui-vba-trust-bar');
	await expect(trust.getByRole('button', { name: 'Enable Content' })).toBeVisible();
	const host = page.locator('.document-host:not([hidden])');
	await host.getByRole('tab', { name: 'View', exact: true }).click();
	await host.getByRole('button', { name: 'Macros', exact: true }).click();
	const macros = host.locator('office-ui-vba-macros-dialog');
	await macros.getByRole('option', { name: /Hello/u }).click();
	const run = macros.getByRole('button', { name: 'Run', exact: true });
	await expect(run).toBeDisabled();
	await macros.getByRole('button', { name: 'Enable Content' }).click();
	await expect(trust).toHaveCount(0);
	await expect(run).toBeEnabled();
});
