/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import JSZip from 'jszip';

import { resetTabSession } from './support/deck';

const source = fileURLToPath(
	new URL('../../src/core/vba/__fixtures__/vba-powerpoint.pptm', import.meta.url),
);
const macro = [
	'Public Sub Hello()',
	'    MsgBox "Slide ID: " & ActivePresentation.Slides.FindBySlideID(ActivePresentation.Slides(1).SlideID).SlideID',
	'End Sub',
	'',
].join('\n');

test('PowerPoint runs and saves an edited macro in the standalone viewer', async ({
	page,
}, info) => {
	await page.goto('/');
	await page.locator('#file-input').setInputFiles(source);
	const enable = page.getByRole('button', { name: 'Enable Content' });
	await expect(enable).toBeVisible();
	const toolbar = page.getByRole('toolbar', { name: 'Presentation toolbar' });
	await toolbar.getByRole('tab', { name: 'View', exact: true }).click();
	const openMacros = toolbar.getByRole('button', { name: 'Macros', exact: true });
	await openMacros.click();
	const macros = page.locator('office-ui-vba-macros-dialog');
	await macros.getByRole('option', { name: /Hello/u }).click();
	await expect(macros.getByRole('button', { name: 'Run' })).toHaveAttribute(
		'aria-disabled',
		'true',
	);
	await expect(macros.getByRole('button', { name: 'Enable Content' })).toBeVisible();
	await page.keyboard.press('Escape');
	await openMacros.focus();
	await page.keyboard.press('Alt+F11');
	const editor = page.locator('office-ui-vba-editor');
	const code = editor.getByRole('textbox', { name: 'Module1 (Code)' });
	await code.fill(macro);
	await code.press('Control+Home');
	await code.press('ArrowDown');
	const run = editor.getByRole('button', { name: 'Run Sub', exact: true });
	const consent = editor.getByRole('button', { name: 'Enable Content' });
	await run.click();
	await expect(consent).toBeFocused();
	await consent.click();
	await expect(enable).toHaveCount(0);
	await code.press('F5');
	const message = page.locator('office-ui-vba-msgbox');
	await expect(message.getByText(/^Slide ID: [1-9][0-9]*$/u)).toBeVisible();
	await message.getByRole('button', { name: 'OK' }).click();
	await expect(page.getByRole('button', { name: 'End Presentation' })).toHaveCount(0);
	await page.screenshot({ path: info.outputPath('standalone-powerpoint-vba.png') });
	await editor.getByRole('button', { name: 'Close', exact: true }).press('Enter');
	await expect(editor).toHaveCount(0);
	await toolbar.getByRole('tab', { name: 'File', exact: true }).click();
	const savePromise = page.waitForEvent('download');
	await page
		.getByRole('dialog', { name: 'File' })
		.getByRole('button', { name: 'Save', exact: true })
		.click();
	const saved = await savePromise;
	expect(saved.suggestedFilename()).toMatch(/\.pptm$/iu);
	const savedBytes = await readFile(await saved.path());
	const savedPackage = await JSZip.loadAsync(savedBytes);
	expect(savedPackage.file('ppt/vbaProject.bin')).toBeTruthy();

	const backstage = page.getByRole('dialog', { name: 'File' });
	await toolbar.getByRole('tab', { name: 'File', exact: true }).click();
	await backstage.getByRole('button', { name: 'Save As', exact: true }).click();
	const exportPromise = page.waitForEvent('download');
	await backstage.getByRole('button', { name: /^PowerPoint Presentation\b/u }).click();
	const exported = await exportPromise;
	expect(exported.suggestedFilename()).toMatch(/\.pptx$/iu);
	const exportedPackage = await JSZip.loadAsync(await readFile(await exported.path()));
	expect(exportedPackage.file('ppt/vbaProject.bin')).toBeNull();

	await resetTabSession(page);
	await page.goto('/');
	await page.locator('#file-input').setInputFiles({
		name: 'Edited presentation.pptm',
		mimeType: 'application/vnd.ms-powerpoint.presentation.macroEnabled.12',
		buffer: savedBytes,
	});
	await expect(enable).toBeVisible();
	await enable.focus();
	await page.keyboard.press('Alt+F11');
	await expect(code).toHaveValue(macro);
});
