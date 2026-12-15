/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
import { readFile } from 'node:fs/promises';

import { expect, test } from '@playwright/test';
import JSZip from 'jszip';

import { buildBasicPresentation } from '../../src/core/vba/test-support/basic-presentation';
import { elementWithText, ribbon } from './support/deck';

test('Impress edits an imported text frame only after selection and consent, then saves a PowerPoint copy', async ({
	page,
}) => {
	await page.goto('/');
	await page.locator('#file-input').setInputFiles({
		name: 'Greeting.odp',
		mimeType: 'application/vnd.oasis.opendocument.presentation',
		buffer: Buffer.from(await buildBasicPresentation()),
	});
	await expect(elementWithText(page, 'Hello')).toBeVisible();
	await expect(page.getByText(/Only text frames were imported/u).first()).toBeVisible();
	await expect(page.locator('office-ui-vba-trust-bar')).toHaveCount(0);
	const toolbar = ribbon(page);
	await toolbar.getByRole('tab', { name: 'View', exact: true }).click();
	await toolbar.getByRole('button', { name: 'Macros', exact: true }).click();
	const picker = page.locator('office-ui-vba-basic-picker');
	const next = picker.getByRole('button', { name: 'Continue' });
	await expect(next).toBeDisabled();
	await picker.getByRole('checkbox', { name: 'Standard.Entry' }).check();
	await expect(picker.getByRole('checkbox', { name: 'Reports.Helpers' })).not.toBeChecked();
	await next.click();
	const macros = page.locator('office-ui-vba-macros-dialog');
	const entries = macros.getByRole('listbox');
	await expect(entries.getByRole('option')).toHaveCount(1);
	await entries.getByRole('option', { name: 'Greet', exact: true }).click();
	const run = macros.getByRole('button', { name: 'Run', exact: true });
	await expect(run).toBeDisabled();
	await macros.getByRole('button', { name: 'Enable Content' }).click();
	await expect(elementWithText(page, 'Hello Impress')).toHaveCount(0);
	await run.click();
	await expect(elementWithText(page, 'Hello Impress')).toBeVisible();
	const emphatic = () =>
		page.evaluate(() => {
			const shape = window.__pptxViewer.getSlides()[0]!.elements[0]!;
			if (shape.type !== 'shape' && shape.type !== 'text') return false;
			return !!shape.textSegments?.some(
				(s) =>
					s.text === 'Impress' &&
					s.style.bold &&
					s.style.fontFamily === 'Georgia' &&
					s.style.fontSize === 32,
			);
		});
	await expect.poll(emphatic).toBe(true);
	await page.getByRole('button', { name: 'Undo', exact: true }).first().click();
	await expect.poll(emphatic).toBe(false);
	await page.getByRole('button', { name: 'Redo', exact: true }).first().click();
	await expect.poll(emphatic).toBe(true);

	await toolbar.getByRole('tab', { name: 'File', exact: true }).click();
	const backstage = page.getByRole('dialog', { name: 'File' });
	await backstage.getByRole('button', { name: 'Save As', exact: true }).click();
	const exported = page.waitForEvent('download');
	await backstage.getByRole('button', { name: /^PowerPoint Presentation\b/u }).click();
	const saved = await exported;
	expect(saved.suggestedFilename()).toMatch(/\.pptx$/iu);
	const zip = await JSZip.loadAsync(await readFile(await saved.path()));
	expect(zip.file(/^Basic\//)).toEqual([]);
	expect(zip.file('ppt/vbaProject.bin')).toBeNull();
	const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
	const runs = await page.evaluate((source) => {
		const slide = new DOMParser().parseFromString(source, 'application/xml');
		return [...slide.getElementsByTagNameNS('*', 'r')].slice(0, 2).map((run) => {
			const attributes = run.getElementsByTagNameNS('*', 'rPr')[0];
			return {
				text: run.getElementsByTagNameNS('*', 't')[0]?.textContent,
				bold: attributes?.getAttribute('b') === '1',
				size: attributes?.getAttribute('sz'),
				family: attributes?.getElementsByTagNameNS('*', 'latin')[0]?.getAttribute('typeface'),
			};
		});
	}, xml);
	expect(runs).toMatchObject([
		{ text: 'Hello ', bold: false },
		{ text: 'Impress', bold: true, size: '2400', family: 'Georgia' },
	]);
});
