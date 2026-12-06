/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';

import { loadDeck, resetTabSession } from './support/deck';

const source = fileURLToPath(
	new URL('../../src/core/vba/__fixtures__/vba-powerpoint.pptm', import.meta.url),
);
const macro = [
	'Public Sub Hello()',
	'    MsgBox "Slide count: " & ActivePresentation.Slides.Count',
	'End Sub',
	'',
].join('\n');

test('PowerPoint runs and saves an edited macro in the standalone viewer', async ({
	page,
}, info) => {
	await loadDeck(page, source);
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
	await page.keyboard.press('Escape');
	await enable.click();
	await expect(enable).toHaveCount(0);
	await openMacros.focus();
	await page.keyboard.press('Alt+F11');
	const editor = page.locator('office-ui-vba-editor');
	const code = editor.getByRole('textbox', { name: 'Module1 (Code)' });
	await code.fill(macro);
	await code.press('Control+Home');
	await code.press('ArrowDown');
	await editor.getByRole('button', { name: 'Run Sub', exact: true }).click();
	const message = page.locator('office-ui-vba-msgbox');
	await expect(message.getByText(/^Slide count: [1-9][0-9]*$/u)).toBeVisible();
	await message.getByRole('button', { name: 'OK' }).click();
	await page.screenshot({ path: info.outputPath('standalone-powerpoint-vba.png') });
	await editor.getByRole('button', { name: 'Close', exact: true }).press('Enter');
	await toolbar.getByRole('tab', { name: 'File', exact: true }).click();
	const savePromise = page.waitForEvent('download');
	await page
		.getByRole('dialog', { name: 'File' })
		.getByRole('button', { name: 'Save', exact: true })
		.click();
	const saved = await savePromise;
	expect(saved.suggestedFilename()).toMatch(/\.pptm$/iu);

	await resetTabSession(page);
	await page.goto('/');
	await page.locator('#file-input').setInputFiles({
		name: 'Edited presentation.pptm',
		mimeType: 'application/vnd.ms-powerpoint.presentation.macroEnabled.12',
		buffer: await readFile(await saved.path()),
	});
	await expect(enable).toBeVisible();
	await enable.focus();
	await page.keyboard.press('Alt+F11');
	await expect(code).toHaveValue(macro);
});
