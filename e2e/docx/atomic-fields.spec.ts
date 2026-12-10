import { expect, test } from '@playwright/test';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { editorSelectionText, fileInput } from './helpers';
import { fieldDocx } from './field-fixtures';

type Field = {
	instruction: string;
	paragraphId: string;
	runIndex: number;
	fieldInstanceId?: string;
};

for (const simple of [true, false])
	test(`an atomic ${simple ? 'simple' : 'complex'} field is selected whole by a click, reported, and deleted whole in Print Layout`, async ({
		page,
	}) => {
		await page.goto('/?framework=vanilla');
		await (
			await fileInput(page)
		).setInputFiles({
			name: 'field.docx',
			mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
			buffer: await fieldDocx(simple),
		});
		const editor = page.locator('docx-editor');
		const body = editor.locator('.ProseMirror');
		await expect(editor.locator('[data-field="AUTHOR"]').first()).toContainText('Ann');
		await editor.getByRole('tab', { name: 'View', exact: true }).click();
		await editor.getByRole('combobox', { name: 'Layout view', exact: true }).selectOption('print');
		await expect(editor.locator('.dve-canvas')).toHaveAttribute('data-document-view', 'print');
		const line = editor.locator('.dve-print-line', { hasText: 'Author:' }).first();
		await expect(line).toBeVisible();
		await editor.evaluate((element) => {
			const host = element as DocxEditorElement;
			host.atomicFields = true;
			const seen: unknown[] = [];
			(window as unknown as { fields: unknown[] }).fields = seen;
			host.addEventListener('field-select', (event) => seen.push(event.detail));
		});
		const fields = () => page.evaluate(() => (window as unknown as { fields: Field[] }).fields);
		const fieldRuns = () =>
			editor.evaluate((element) =>
				(element as DocxEditorElement).documentModel!.blocks.flatMap((block) =>
					block.type === 'paragraph'
						? block.runs.filter((run) => run.field || run.fieldChar).map((run) => run.text)
						: [],
				),
			);

		// A click between two letters of the result selects the whole field and reports it.
		const point = await line.evaluate((node) => {
			const walker = document.createTreeWalker(node, NodeFilter.SHOW_TEXT);
			for (let text = walker.nextNode(); text; text = walker.nextNode()) {
				const at = text.textContent!.indexOf('Ann');
				if (at < 0) continue;
				const range = document.createRange();
				range.setStart(text, at + 1);
				range.setEnd(text, at + 2);
				const rect = range.getBoundingClientRect();
				return { x: rect.left, y: rect.top + rect.height / 2 };
			}
			return undefined;
		});
		await page.mouse.click(point!.x, point!.y);
		await expect.poll(() => editorSelectionText(editor)).toBe('Ann');
		await expect.poll(fields).toHaveLength(1);
		expect((await fields())[0]).toMatchObject({
			instruction: 'AUTHOR',
			runIndex: 1,
			fieldInstanceId: simple ? 'p0:simple-field-0' : 'p0:field-0',
		});

		// The reported id brings the field into view: the highlight covers the clicked point.
		const id = (await fields())[0]!.fieldInstanceId!;
		expect(
			await editor.evaluate(
				(element, fieldInstanceId) => (element as DocxEditorElement).reveal({ fieldInstanceId }),
				id,
			),
		).toBe(true);
		const box = (await editor.locator('.dve-print-reveal').first().boundingBox())!;
		expect(box.x).toBeLessThanOrEqual(point!.x);
		expect(box.x + box.width).toBeGreaterThanOrEqual(point!.x);
		await expect.poll(() => editorSelectionText(editor)).toBe('Ann');

		// Right leaves the field; what is typed next goes after it, its result is unchanged.
		await page.keyboard.press('ArrowRight');
		await page.keyboard.type('Z');
		await expect(body).toContainText('Author: AnnZ wrote this.');
		expect((await fieldRuns()).join('')).toBe('Ann');

		// Backspace beside the field selects it, the next one deletes it whole.
		await page.keyboard.press('ArrowLeft');
		await page.keyboard.press('Backspace');
		await expect.poll(() => editorSelectionText(editor)).toBe('Ann');
		await page.keyboard.press('Backspace');
		await expect(body).toContainText('Author: Z wrote this.');
		expect(await fieldRuns()).toEqual([]);
	});
