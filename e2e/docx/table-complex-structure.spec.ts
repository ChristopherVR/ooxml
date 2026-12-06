// Row and column structure edits on a table with a field, a bookmark across rows, a tracked row
// and a vertical merge, and on one with rows of different lengths, a legacy hMerge and custom XML
// (both used to open read-only for structure), and Word's Delete Cells and Insert Cells dialogs
// from the Table Layout tab and the context menu.
import { expect, test, type Locator, type Page } from '@playwright/test';
import { dialogByHeading, editorSelectionText, fileInput, reopenDocument } from './helpers';
import { savedDocument } from './saved-document';
import { complexTableFixture, offsetTableFixture } from './support/complex-table-fixture';

test.use({ viewport: { width: 1366, height: 1000 } });

const FRAMEWORKS = ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'];
type Shape = string[][];

const surface = (page: Page) => page.locator('docx-editor .ProseMirror').first();
const table = (page: Page) => surface(page).locator('> table').first();

const shapeOf = (node: Locator): Promise<Shape> =>
	node.evaluate((element) =>
		Array.from(element.querySelectorAll(':scope > tbody > tr, :scope > tr')).map((row) =>
			Array.from(row.children)
				.filter((cell) => cell.tagName === 'TD' || cell.tagName === 'TH')
				.map((cell) => {
					const text = Array.from(cell.querySelectorAll(':scope > p'))
						.map((p) => (p.textContent ?? '').trim())
						.filter(Boolean)
						.join(' ');
					const rows = Number(cell.getAttribute('rowspan') ?? 1);
					return `${text}${rows > 1 ? `|r${rows}` : ''}`;
				}),
		),
	);

const BEFORE: Shape = [
	['A1|r2', 'A2', 'A3'],
	['B2', 'B3'],
	['C1', 'C2', 'C3'],
];

const OFFSETS: Shape = [
	['X1', 'X3'],
	['Y2', 'Y3'],
	['Z1', 'Z2', 'Z3'],
];

async function open(page: Page, framework: string, offsets = false): Promise<Locator> {
	await page.goto(`/?framework=${framework}`);
	await (
		await fileInput(page)
	).setInputFiles({
		name: 'complex.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await (offsets ? offsetTableFixture() : complexTableFixture()),
	});
	await expect(surface(page)).toContainText('After');
	expect(await shapeOf(table(page))).toEqual(offsets ? OFFSETS : BEFORE);
	return page.locator('docx-editor');
}

async function caretIn(editor: Locator, text: string) {
	await editor.evaluate((element, wanted) => {
		/* eslint-disable @typescript-eslint/no-explicit-any */
		const view = (element as any).view;
		let at = -1;
		view.state.doc.descendants((node: any, pos: number) => {
			if (at < 0 && node.type.name === 'paragraph' && node.textContent === wanted) at = pos + 1;
		});
		if (at < 0) throw new Error(`cell ${wanted} not found`);
		const Selection = Object.getPrototypeOf(view.state.selection.constructor);
		view.focus();
		view.dispatch(
			view.state.tr.setSelection(
				Selection.fromJSON(view.state.doc, { type: 'text', anchor: at, head: at + wanted.length }),
			),
		);
	}, text);
	await expect.poll(() => editorSelectionText(editor)).toContain(text);
}

async function ribbon(editor: Locator, name: string) {
	await editor.getByRole('tab', { name: 'Table Layout', exact: true }).click();
	const button = editor.getByRole('button', { name, exact: true });
	await expect(button).toBeEnabled();
	await button.click();
}

async function chooseInDialog(editor: Locator, title: string, choice: string) {
	const dialog = dialogByHeading(editor, title);
	await expect(dialog.getByRole('radio', { name: choice })).toBeEnabled();
	await dialog.getByRole('radio', { name: choice }).check();
	await dialog.getByRole('button', { name: 'OK', exact: true }).click();
	await expect(dialog.getByRole('radio', { name: choice })).toBeHidden();
}

async function reloadSaved(page: Page, name: string): Promise<string> {
	const { bytes, xml } = await savedDocument(page, name);
	await reopenDocument(page, name, bytes);
	await expect(surface(page)).toContainText('After');
	return xml;
}

for (const framework of FRAMEWORKS)
	test.describe(framework, () => {
		test('inserts a row inside the vertical merge, keeping the field, bookmark and revision', async ({
			page,
		}) => {
			const editor = await open(page, framework);
			await caretIn(editor, 'B2');
			await ribbon(editor, 'Insert row above');
			const after: Shape = [['A1|r3', 'A2', 'A3'], ['', ''], ['B2', 'B3'], BEFORE[2]!];
			await expect.poll(() => shapeOf(table(page))).toEqual(after);
			await editor.evaluate((element) => (element as any).view.focus());
			await page.keyboard.press('Control+z');
			await expect.poll(() => shapeOf(table(page))).toEqual(BEFORE);
			await page.keyboard.press('Control+y');
			await expect.poll(() => shapeOf(table(page))).toEqual(after);
			const xml = await reloadSaved(page, `${framework}-complex-row.docx`);
			expect(await shapeOf(table(page))).toEqual(after);
			expect(xml).toContain('SEQ Item');
			expect(xml).toContain('<w:bookmarkStart w:id="1" w:name="Span"/>');
			expect(xml.match(/<w:ins /g)).toHaveLength(1);
		});

		test('Delete Cells shifts the cells below up', async ({ page }) => {
			const editor = await open(page, framework);
			await caretIn(editor, 'A3');
			await ribbon(editor, 'Delete cells');
			const dialog = dialogByHeading(editor, 'Delete cells');
			// The cell below is part of a vertical merge's row, but A3's column has none.
			await expect(dialog.getByRole('radio', { name: 'Shift cells left' })).toBeEnabled();
			await chooseInDialog(editor, 'Delete cells', 'Shift cells up');
			const after: Shape = [
				['A1|r2', 'A2', 'B3'],
				['B2', 'C3'],
				['C1', 'C2', ''],
			];
			await expect.poll(() => shapeOf(table(page))).toEqual(after);
			await reloadSaved(page, `${framework}-complex-delete-cells.docx`);
			expect(await shapeOf(table(page))).toEqual(after);
		});

		test('Insert Cells from the context menu shifts the cells down', async ({ page }) => {
			const editor = await open(page, framework);
			await caretIn(editor, 'C2');
			await surface(page).getByText('C2', { exact: true }).click({ button: 'right' });
			await editor
				.getByRole('menu')
				.getByRole('menuitem', { name: 'Insert cells', exact: true })
				.click();
			await chooseInDialog(editor, 'Insert cells', 'Shift cells down');
			const after: Shape = [...BEFORE.slice(0, 2), ['C1', '', 'C3'], ['', 'C2', '']];
			await expect.poll(() => shapeOf(table(page))).toEqual(after);
			await reloadSaved(page, `${framework}-complex-insert-cells.docx`);
			expect(await shapeOf(table(page))).toEqual(after);
		});

		test('edits rows of different lengths, a legacy merge and custom XML like Word', async ({
			page,
		}) => {
			const editor = await open(page, framework, true);
			await caretIn(editor, 'Z2');
			await ribbon(editor, 'Delete cells');
			await chooseInDialog(editor, 'Delete cells', 'Shift cells left');
			const shifted: Shape = [
				['X1', 'X3'],
				['Y2', 'Y3'],
				['Z1', 'Z3'],
			];
			await expect.poll(() => shapeOf(table(page))).toEqual(shifted);
			await caretIn(editor, 'Y2');
			await ribbon(editor, 'Insert column right');
			// The column goes in by grid position: Z3 now stands in Y2's column.
			const after: Shape = [
				['X1', '', 'X3'],
				['Y2', '', 'Y3'],
				['Z1', 'Z3', ''],
			];
			await expect.poll(() => shapeOf(table(page))).toEqual(after);
			const xml = await reloadSaved(page, `${framework}-offsets.docx`);
			expect(await shapeOf(table(page))).toEqual(after);
			// Saved as Word 16 saves the same edits: gridSpan for the old merge, the row offsets
			// kept, the shifted row ending short, and the custom XML still around its row.
			expect(xml).not.toContain('hMerge');
			expect(xml).toContain('<w:gridBefore w:val="1"/>');
			expect(xml).toContain('<w:gridAfter w:val="1"/><w:wAfter w:w="2000" w:type="dxa"/>');
			expect(xml).toContain('<w:customXml w:uri="urn:example" w:element="line"><w:tr>');
		});
	});
