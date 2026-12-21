// Building block gallery content controls: inserted from the ribbon, filled from the list that a
// click in the prompt opens in each layout, or that the context menu opens.
import { expect, test } from '@playwright/test';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { savedDocument } from './saved-document';
import { newDocument, reveal } from './helpers';

for (const mode of ['draft', 'print'])
	test(`a gallery control offers and takes building blocks in ${mode} view`, async ({ page }) => {
		const errors: string[] = [];
		page.on('pageerror', (error) => errors.push(error.message));
		await page.setViewportSize({ width: 1700, height: 900 });
		await page.goto('/?framework=vanilla');
		await newDocument(page);
		const editor = page.locator('docx-editor');
		await editor.evaluate((element) => {
			const host = element as DocxEditorElement;
			const paragraph = (text: string) => ({
				type: 'paragraph' as const,
				id: `entry-${text}`,
				runs: [{ text }],
			});
			host.documentModel = {
				...host.documentModel!,
				glossary: [
					{
						name: 'Terms',
						gallery: 'docParts',
						category: 'General',
						blocks: [paragraph('Net 30')],
					},
					{
						name: 'Closing',
						gallery: 'docParts',
						category: 'General',
						blocks: [paragraph('Regards'), paragraph('The team')],
					},
				],
			};
		});
		await editor.getByRole('tab', { name: 'View', exact: true }).click();
		const layout = editor.getByRole('combobox', { name: 'Layout view' });
		await reveal(editor, layout);
		await layout.selectOption(mode);
		await editor.locator('.ProseMirror').focus();
		await editor.getByRole('tab', { name: 'Insert', exact: true }).click();
		const insert = editor.getByRole('combobox', { name: 'Content control', exact: true });
		await reveal(editor, insert);
		await insert.selectOption('docPartList');
		const surface = editor.locator(mode === 'print' ? '.dve-print-pages' : '.ProseMirror');
		await surface.getByText('building', { exact: false }).first().click();
		const list = editor.getByRole('listbox');
		await expect(list.getByRole('option')).toHaveText(['Terms', 'Closing']);
		await page.keyboard.press('Escape');
		await expect(list).toBeHidden();
		await surface.getByText('building', { exact: false }).first().click();
		await list.getByRole('option', { name: 'Terms' }).click();
		await expect(editor.locator('.ProseMirror p')).toHaveText(['Net 30']);

		await surface.getByText('Net', { exact: false }).first().click({ button: 'right' });
		await editor.getByRole('menuitem', { name: 'Choose Building Block…', exact: true }).click();
		await list.getByRole('option', { name: 'Closing' }).click();
		await expect(editor.locator('.ProseMirror p')).toHaveText(['Regards', 'The team']);
		const { xml } = await savedDocument(page, `ui-gallery-control-${mode}.docx`);
		expect(xml.match(/<w:docPartGallery w:val="Quick Parts"\/>/g)).toHaveLength(1);
		expect(xml).not.toContain('showingPlcHdr');
		await page.keyboard.press('Control+z');
		await expect(editor.locator('.ProseMirror p')).toHaveText(['Net 30']);
		expect(errors).toEqual([]);
	});
