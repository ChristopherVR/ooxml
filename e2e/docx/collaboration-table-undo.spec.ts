import { expect, test, type Locator } from '@playwright/test';
import JSZip from 'jszip';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { clickInEditor } from './helpers';

test.use({ viewport: { width: 3000, height: 1100 } });

const surface = (editor: Locator) => editor.locator('.ProseMirror');
const cells = (editor: Locator) => surface(editor).locator('td');

// A collaborator's cursor may put a name next to the text in a cell.
const cellText = (editor: Locator) =>
	cells(editor).evaluateAll((nodes) =>
		nodes.map((node) => {
			const copy = node.cloneNode(true) as Element;
			copy.querySelectorAll('.dve-peer-cursor').forEach((cursor) => cursor.remove());
			return copy.textContent;
		}),
	);

async function savedTable(editor: Locator) {
	const bytes = await editor.evaluate(async (element) =>
		Array.from(await (element as DocxEditorElement).saveBytes()),
	);
	const zip = await JSZip.loadAsync(Uint8Array.from(bytes));
	const xml = await zip.file('word/document.xml')!.async('string');
	return [...xml.matchAll(/<w:tbl[ >][\s\S]*?<\/w:tbl>/g)].map(([table]) =>
		[...table.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map(([, value]) => value),
	);
}

for (const [host, guest, axis] of [
	['vanilla', 'react', 'row'],
	['vue', 'angular', 'column'],
	['svelte', 'solid', 'row'],
] as const) {
	test(`${host} and ${guest} can undo deleting the last ${axis}s together in a Yjs room`, async ({
		page,
	}) => {
		const errors: string[] = [];
		page.on('pageerror', (error) => errors.push(error.message));
		await page.goto(`/collaboration.html?framework=${host}&guest=${guest}&mode=yjs`);
		const a = page.locator('#peer-a docx-editor');
		const b = page.locator('#peer-b docx-editor');
		await expect(page.locator('#collaboration-status')).toContainText('Synced');
		await clickInEditor(surface(a));
		await page.keyboard.press('Control+End');
		await a.getByRole('tab', { name: 'Insert', exact: true }).click();
		await a.getByRole('button', { name: 'Insert table', exact: true }).click();
		await a.locator('.table-picker [role="gridcell"][data-rows="2"][data-columns="2"]').click();
		const original = ['North', '12', 'South', '34'];
		for (const [i, value] of original.entries()) {
			await clickInEditor(cells(a).nth(i));
			await page.keyboard.type(value);
		}
		await expect.poll(() => cellText(b)).toEqual(original);
		const remove = async (editor: Locator, index: number) => {
			await clickInEditor(cells(editor).nth(index));
			await editor.getByRole('tab', { name: 'Table Layout', exact: true }).click();
			await editor.getByRole('button', { name: `Delete ${axis}`, exact: true }).click();
		};
		await page.getByRole('button', { name: 'Pause delivery' }).click();
		await remove(a, 0);
		await remove(b, 3);
		await page.getByRole('button', { name: 'Resume delivery' }).click();
		for (const editor of [a, b]) {
			await expect(surface(editor).locator('table')).toHaveCount(0);
			expect(await savedTable(editor)).toEqual([]);
		}
		await clickInEditor(surface(b));
		await page.keyboard.press('Control+z');
		const partial = axis === 'row' ? ['South', '34'] : ['12', '34'];
		for (const editor of [a, b]) await expect.poll(() => cellText(editor)).toEqual(partial);
		await clickInEditor(surface(a));
		await page.keyboard.press('Control+z');
		for (const editor of [a, b]) {
			await expect.poll(() => cellText(editor)).toEqual(original);
			expect(await savedTable(editor)).toEqual([original]);
			await expect(surface(editor)).toContainText('Shared document');
		}
		expect(errors).toEqual([]);
	});
}
