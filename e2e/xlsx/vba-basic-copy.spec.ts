import { readFile } from 'node:fs/promises';
import { expect, test } from '@playwright/test';
import { listOpenDocumentBasicModules, inspectBasicVbaProject } from 'ooxml-core/vba/run';
import { buildBasicWorkbook } from '../../src/core/vba/test-support/basic-package';
import { editor, FRAMEWORKS, grid, landingFileInput, openLanding, pageErrors } from './helpers';

for (const framework of FRAMEWORKS)
	test(`${framework}: ODS Save As copies only explicitly selected Basic modules`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		await (
			await landingFileInput(page)
		).setInputFiles({
			name: 'Report.ods',
			mimeType: 'application/vnd.oasis.opendocument.spreadsheet',
			buffer: Buffer.from(await buildBasicWorkbook()),
		});
		await expect(grid(page)).toBeVisible();
		const host = editor(page);
		const trust = host.locator('office-ui-vba-trust-bar');
		await host.getByRole('button', { name: 'File', exact: true }).click();
		await host.locator('[data-backstage-item="saveAs"]').click();
		const backstage = host.locator('office-ui-backstage');
		await backstage
			.locator('button.xve-backstage-primary')
			.filter({ hasText: /^Save$/ })
			.click();
		const dialog = host.locator('office-ui-vba-basic-picker');
		const modal = dialog.getByRole('dialog', { name: 'Save an ODS copy' });
		await expect(modal).toBeVisible();
		await expect(dialog.getByRole('button', { name: 'Save without macros' })).toBeEnabled();
		const helpers = dialog.getByRole('checkbox', { name: 'Reports.Helpers' });
		await expect(helpers).not.toBeChecked();
		await helpers.press('Space');
		await expect(helpers).toBeChecked();
		await expect(dialog.getByRole('checkbox', { name: 'Standard.Entry' })).not.toBeChecked();
		await expect(trust).toHaveCount(0);
		const saving = page.waitForEvent('download');
		await dialog.getByRole('button', { name: 'Save with selected macros' }).press('Enter');
		const download = await saving;
		expect(download.suggestedFilename()).toBe('Copy of Report.ods');
		const bytes = await readFile(await download.path());
		const entries = await listOpenDocumentBasicModules(bytes, 'spreadsheet');
		expect(entries).toEqual([{ library: 'Reports', name: 'Helpers' }]);
		const project = await inspectBasicVbaProject(bytes, 'spreadsheet', entries);
		expect(project.modules()[0]?.code).toContain('WriteFromVba');
		await expect(trust).toHaveCount(0);
		await expect(dialog).toHaveCount(0);
		expect(errors).toEqual([]);
	});
