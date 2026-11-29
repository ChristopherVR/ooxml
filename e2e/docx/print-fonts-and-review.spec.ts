import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { newDocument } from './helpers';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';

test('the public review mode applies on load and relayouts a read-only document', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1700, height: 1000 });
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('combobox', { name: 'Layout view', exact: true }).selectOption('print');
	await editor.evaluate(async (element) => {
		const host = element as DocxEditorElement;
		host.documentModel = {
			...host.documentModel!,
			blocks: [
				{
					type: 'paragraph',
					id: 'revised',
					runs: [
						{ text: 'Deleted ', revision: { kind: 'delete', author: 'Author', id: '1' } },
						{ text: 'Inserted', revision: { kind: 'insert', author: 'Author', id: '2' } },
					],
				},
			],
		};
		const bytes = await host.saveBytes();
		host.readOnly = true;
		host.setAttribute('review-display', 'final');
		await host.load(bytes);
	});
	const line = editor.locator('.dve-print-line').first();
	await expect(line).toHaveText('Inserted');
	await editor.evaluate((element) => ((element as DocxEditorElement).reviewDisplay = 'original'));
	await expect(line).toHaveText('Deleted');
	await expect(editor).toHaveAttribute('review-display', 'original');
	await editor.evaluate((element) => element.removeAttribute('review-display'));
	await expect(line).toHaveText('Deleted Inserted');
	expect(await editor.evaluate((element) => (element as DocxEditorElement).dirty)).toBe(false);
});

test('Word issues render caps, synthetic italic, and review modes in Print Layout', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1700, height: 1000 });
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	const fontRoot = new URL('../../src/core/docx/pdf-export/__fixtures__/fonts/', import.meta.url);
	const entries = await Promise.all(
		[
			['LiberationSerif-Regular', false, false],
			['LiberationSans-Bold', true, false],
			['NotoSerif-Regular', false, true],
		].map(async ([name, bold, italic]) => ({
			family: 'Report Fixture',
			bold: Boolean(bold),
			italic: Boolean(italic),
			data: [...(await readFile(new URL(String(name) + '.subset.ttf', fontRoot)))],
		})),
	);
	await editor.evaluate((element, fonts) => {
		const host = element as DocxEditorElement;
		host.fonts = fonts.map((font) => ({ ...font, data: new Uint8Array(font.data) }));
		const deleted = { kind: 'delete' as const, author: 'Author', id: '1' };
		const inserted = { kind: 'insert' as const, author: 'Author', id: '2' };
		host.documentModel = {
			...host.documentModel!,
			blocks: [
				{ type: 'paragraph', id: 'caps', runs: [{ text: 'Lorem Ipsum', smallCaps: true }] },
				{
					type: 'paragraph',
					id: 'face',
					runs: [{ text: 'BoldItalic', bold: true, italic: true, fontFamily: 'Report Fixture' }],
				},
				{
					type: 'paragraph',
					id: 'before',
					runs: [{ text: 'Prefix ', revision: inserted }],
					markRevision: deleted,
				},
				{
					type: 'paragraph',
					id: 'after',
					runs: [{ text: 'Delete ', revision: deleted }, { text: 'suffix' }],
				},
			],
		};
	}, entries);
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('combobox', { name: 'Layout view', exact: true }).selectOption('print');
	const caps = editor.locator('.dve-print-line[data-block-id="caps"] .dve-small-caps').first();
	await expect(caps).toBeVisible();
	await expect(caps).toHaveCSS('position', 'static');
	await expect(caps).toHaveCSS('vertical-align', 'baseline');
	const italic = editor.locator('.dve-print-line[data-block-id="face"] > span').first();
	await expect
		.poll(() => italic.evaluate((span) => getComputedStyle(span).transform))
		.not.toBe('none');
	await expect(italic).toHaveCSS('font-style', 'normal');
	await expect(editor.locator('.dve-print-line[data-block-id="before"] > span').first()).toHaveCSS(
		'text-decoration-line',
		'underline',
	);
	const updated = editor.locator('.dve-print-line[data-block-id="after"]');
	await expect(updated.locator('span').first()).toHaveCSS('text-decoration-line', 'line-through');
	await expect
		.poll(() => updated.evaluate((line) => getComputedStyle(line, '::before').borderLeftWidth))
		.toBe('1px');
	await editor.getByRole('tab', { name: 'Review', exact: true }).click();
	await editor
		.getByRole('combobox', { name: 'Display for review', exact: true })
		.selectOption('final', { force: true });
	await expect(editor.locator('.dve-print-line[data-block-id="after"]')).toHaveText(
		'Prefix suffix',
	);
	await expect(editor.locator('.dve-print-line[data-block-id="before"]')).toHaveCount(0);
});
