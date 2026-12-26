import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { createVbaProjectModel } from 'ooxml-core/vba';
import { createEditSession, createWorkbook, pictureAnchorAt, saveXlsx } from 'ooxml-core/xlsx';
import { editor, FRAMEWORKS, grid, landingFileInput, openLanding, pageErrors } from './helpers';

const TARGET = 'file:///C:\\Team\\Tools.xlsm';
const XLSM = 'application/vnd.ms-excel.sheet.macroEnabled.12';

/** The workbook with the macro. */
async function tools(): Promise<Buffer> {
	const project = createVbaProjectModel('excel', { documentModules: ['ThisWorkbook', 'Sheet1'] });
	project.setModuleCode(
		project.addModule('standard').name,
		`Public Sub Mark()
 Range("E2").Value2 = ThisWorkbook.Name
End Sub
Public Sub Member()
 Range("E3").Value2 = "Member"
End Sub`,
	);
	const book = createWorkbook({ sheets: ['Sheet1'] });
	book.codeName = 'ThisWorkbook';
	book.sheets[0]!.codeName = 'Sheet1';
	return Buffer.from(await saveXlsx(book, { vbaProject: project.toBytes() }));
}

/** A plain workbook with a shape and a grouped shape whose macros are in Tools.xlsm. */
async function caller(): Promise<Buffer> {
	const book = createWorkbook({ sheets: ['Sheet1'] });
	const edit = createEditSession(book);
	for (const row of [5, 9, 13])
		edit.addShape(0, pictureAnchorAt({ row, col: 1 }, 130, 56), {
			kind: 'preset',
			preset: 'roundRect',
			name: 'Box ' + row,
		});
	edit.assignDrawingMacro(0, 0, 'Module1.Mark');
	edit.assignDrawingMacro(0, 1, 'Module1.Member');
	edit.groupDrawings(0, [1, 2], 'Group');
	const zip = await JSZip.loadAsync(await saveXlsx(book));
	const change = async (part: string, edits: (xml: string) => string) => {
		const before = await zip.file(part)!.async('string');
		const after = edits(before);
		expect(after, part).not.toBe(before);
		zip.file(part, after);
	};
	await change('xl/drawings/drawing1.xml', (xml) => xml.replaceAll('[0]!Module1.', '[1]!'));
	await change('[Content_Types].xml', (xml) =>
		xml.replace(
			'</Types>',
			'<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>',
		),
	);
	await change('xl/_rels/workbook.xml.rels', (xml) =>
		xml.replace(
			'</Relationships>',
			'<Relationship Id="rIdTools" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>',
		),
	);
	await change('xl/workbook.xml', (xml) =>
		xml.replace(
			'</sheets>',
			'</sheets><externalReferences><externalReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdTools"/></externalReferences>',
		),
	);
	zip.file(
		'xl/externalLinks/externalLink1.xml',
		'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></externalLink>',
	);
	zip.file(
		'xl/externalLinks/_rels/externalLink1.xml.rels',
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="${TARGET}" TargetMode="External"/></Relationships>`,
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

async function open(page: Page, framework: string) {
	await openLanding(page, framework);
	await (
		await landingFileInput(page)
	).setInputFiles({
		name: 'Budget.xlsx',
		mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		buffer: await caller(),
	});
	await expect(grid(page)).toBeVisible();
	const host = editor(page);
	return {
		host,
		action: (name: string) => host.getByRole('button', { name: 'Run macro ' + name, exact: true }),
		dialog: host.locator('[data-dialog="linked-macro"]'),
		bar: host.locator('office-ui-vba-trust-bar'),
		value: (row: number) =>
			host.evaluate((node, at) => {
				const { workbook } = node as unknown as {
					workbook: { sheets: { rows: Map<number, Map<number, { value: unknown }>> }[] };
				};
				return workbook.sheets[0]!.rows.get(at)?.get(4)?.value ?? null;
			}, row),
	};
}

for (const framework of FRAMEWORKS)
	test(`${framework}: a macro of a linked workbook runs after two consents`, async ({ page }) => {
		const errors = pageErrors(page);
		const { host, action, dialog, bar, value } = await open(page, framework);
		await expect(action('Mark')).toBeVisible();
		// A script cannot ask for the user.
		await action('Mark').evaluate((node) => (node as HTMLButtonElement).click());
		await expect(dialog).toHaveCount(0);

		await action('Mark').press('Enter');
		await expect(host.getByRole('dialog', { name: 'Open Linked Workbook' })).toBeVisible();
		await expect(dialog).toContainText('Tools.xlsm');
		await expect(dialog).toContainText(TARGET);
		await expect(dialog.getByRole('button', { name: 'Cancel' })).toBeFocused();
		await page.keyboard.press('Escape');
		await expect(dialog).toHaveCount(0);
		await expect(bar).toHaveCount(0);

		await action('Mark').click();
		const wrong = page.waitForEvent('filechooser');
		await dialog.getByRole('button', { name: 'Open', exact: true }).click();
		const file = { name: 'Other.xlsm', mimeType: XLSM, buffer: await tools() };
		await (await wrong).setFiles(file);
		await expect(host.getByText('Choose the linked file or use Change Source')).toBeVisible();
		const chooser = page.waitForEvent('filechooser');
		await dialog.getByRole('button', { name: 'Open', exact: true }).click();
		await (await chooser).setFiles({ ...file, name: 'Tools.xlsm' });
		await expect(dialog).toHaveCount(0);
		await expect(bar.getByText('Tools.xlsm')).toBeVisible();
		const enable = bar.getByRole('button', { name: 'Enable Content' });
		await expect(enable).toBeFocused();
		expect(await value(1)).toBeNull();
		await page.keyboard.press('Enter');
		await expect(bar).toHaveCount(0);
		expect(await value(1)).toBeNull();

		await action('Mark').click();
		await expect.poll(() => value(1)).toBe('Tools.xlsm');
		await action('Member').click();
		await expect.poll(() => value(2)).toBe('Member');
		await expect(dialog).toHaveCount(0);
		expect(errors).toEqual([]);
	});

test('the host supplies the linked workbook, or keeps its macros off', async ({ page }) => {
	const { host, action, dialog, bar } = await open(page, 'vanilla');
	const bytes = [...(await tools())];
	await host.evaluate((node, content) => {
		const asked: unknown[] = [];
		Object.assign(window, { asked });
		(node as unknown as { customization: unknown }).customization = {
			dataSources: {
				linkedWorkbooks: {
					resolve: async ({ target, index, purpose }: Record<string, unknown>) => {
						asked.push({ target, index, purpose });
						return { bytes: new Uint8Array(content), name: 'Tools.xlsm', origin: 'internet' };
					},
				},
			},
		};
	}, bytes);
	const asked = () => page.evaluate(() => (window as unknown as { asked: unknown[] }).asked);
	await action('Mark').click();
	await expect(dialog).toContainText(TARGET);
	expect(await asked()).toEqual([]);
	await dialog.getByRole('button', { name: 'Open', exact: true }).click();
	await expect(bar.getByText('Macros are blocked')).toBeVisible();
	await expect(bar.getByRole('button', { name: 'Enable Content' })).toHaveCount(0);
	expect(await asked()).toEqual([{ target: TARGET, index: 0, purpose: 'macro' }]);

	await host.evaluate((node) => {
		(node as unknown as { customization: unknown }).customization = {
			activeContent: { linkedMacros: false },
		};
	});
	await expect(bar).toHaveCount(0);
	await expect(action('Mark')).toHaveCount(0);
});

test('a key that is still held never enables the linked workbook', async ({ page }) => {
	const { host, action, dialog, bar, value } = await open(page, 'vanilla');
	const bytes = [...(await tools())];
	await host.evaluate((node, content) => {
		(node as unknown as { customization: unknown }).customization = {
			dataSources: {
				linkedWorkbooks: { resolve: async () => ({ bytes: new Uint8Array(content) }) },
			},
		};
	}, bytes);
	const enable = bar.getByRole('button', { name: 'Enable Content' });
	await action('Mark').click();
	await dialog.getByRole('button', { name: 'Open', exact: true }).focus();
	// Each further `down` of a key that is not up is a repeat, as of a key that is held.
	await page.keyboard.down('Enter');
	await expect(enable).toBeFocused();
	for (let i = 0; i < 3; i++) await page.keyboard.down('Enter');
	await expect(enable).toBeVisible();
	await page.keyboard.up('Enter');

	await action('Mark').focus();
	await page.keyboard.down('Enter');
	await expect(enable).toBeFocused();
	for (let i = 0; i < 3; i++) await page.keyboard.down('Enter');
	await page.keyboard.up('Enter');
	await expect(enable).toBeVisible();
	expect(await value(1)).toBeNull();

	await page.keyboard.press('Enter');
	await expect(bar).toHaveCount(0);
});
