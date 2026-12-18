import { expect, test, type Page } from '@playwright/test';
import type { EditorView } from 'prosemirror-view';
import { fileInput, newDocument, waitForEditorFocus } from './helpers';
import { multiPageDocx } from './print-click-fixture';

// "Limit formatting to a selection of styles": a protected document disables the formatting
// commands, ignores their shortcuts and still takes typing.
const editor = (page: Page) => page.locator('docx-editor');
const state = (page: Page) =>
	editor(page).evaluate((element) => {
		const { doc } = (element as unknown as { view: EditorView }).view.state;
		let bold = false;
		doc.descendants((node) => {
			if (node.marks.some((mark) => mark.type.name === 'bold')) bold = true;
		});
		return { text: doc.textContent, bold };
	});

test('formatting protection disables Bold and its shortcut but not typing', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	await editor(page).evaluate((element) => {
		const host = element as unknown as { documentModel: Record<string, unknown> };
		const model = host.documentModel;
		model.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'hello' }] }];
		model.protection = { edit: 'none', enforced: true, formatting: true };
		host.documentModel = model;
	});
	await expect.poll(async () => (await state(page)).text).toBe('hello');

	const bold = editor(page).getByRole('button', { name: 'Bold', exact: true });
	await expect(bold).toBeDisabled();
	await expect(bold).toHaveAttribute('title', /restricted by document protection/);

	await editor(page).locator('.ProseMirror').click();
	await page.keyboard.press('Control+A');
	await page.keyboard.press('Control+B');
	await page.keyboard.press('End');
	await page.keyboard.type(' world');
	await expect.poll(async () => (await state(page)).text).toContain('world');
	expect((await state(page)).bold).toBe(false);
	expect(errors).toEqual([]);

	await editor(page).evaluate((element) => {
		const host = element as unknown as { documentModel: Record<string, unknown> };
		const model = host.documentModel;
		model.protection = undefined;
		host.documentModel = model;
	});
	await expect(bold).toBeEnabled();
});

/** Shows `model` members over a fresh document whose one paragraph is "plain **bold** tail". */
async function limited(page: Page, members: Record<string, unknown> = {}) {
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	await editor(page).evaluate((element, extra) => {
		const host = element as unknown as { documentModel: Record<string, unknown> };
		host.documentModel = {
			...host.documentModel,
			blocks: [
				{
					type: 'paragraph',
					id: 'p1',
					runs: [{ text: 'plain ' }, { text: 'bold', bold: true }, { text: ' tail' }],
				},
			],
			protection: { edit: 'none', enforced: true, formatting: true },
			...extra,
		};
	}, members);
	const text = members.blocks ? 'FirstDone: ☐' : 'plain bold tail';
	await expect.poll(async () => (await state(page)).text).toBe(text);
	await editor(page).locator('.ProseMirror').first().click();
}
const runs = (page: Page) =>
	editor(page).evaluate((element) => {
		const result: string[] = [];
		(element as unknown as { view: EditorView }).view.state.doc.descendants((node) => {
			if (node.isText) result.push(`${node.text}:${node.marks.map((mark) => mark.type.name)}`);
		});
		return result;
	});

test('a tracked deletion of bold text stays a revision', async ({ page }) => {
	await limited(page, { trackChanges: true });
	await page.keyboard.press('Home');
	for (let i = 0; i < 6; i++) await page.keyboard.press('ArrowRight');
	for (let i = 0; i < 4; i++) await page.keyboard.press('Shift+ArrowRight');
	await page.keyboard.press('Delete');
	await expect.poll(() => runs(page)).toEqual(['plain :', 'bold:bold,deletion', ' tail:']);
});

test('composed text goes into bold text', async ({ page }) => {
	await limited(page);
	await page.keyboard.press('Home');
	for (let i = 0; i < 8; i++) await page.keyboard.press('ArrowRight');
	const client = await page.context().newCDPSession(page);
	for (const text of ['k', 'ka', '\u304b'])
		await client.send('Input.imeSetComposition', { text, selectionStart: 1, selectionEnd: 1 });
	await client.send('Input.insertText', { text: '\u304b' });
	await expect.poll(() => runs(page)).toEqual(['plain :', 'bo\u304bld:bold', ' tail:']);
});

test('dragging bold text moves it with its formatting', async ({ page }) => {
	await limited(page);
	const bold = editor(page).locator('.ProseMirror strong').first();
	await bold.dblclick();
	const box = (await bold.boundingBox())!;
	const start = (await editor(page).locator('.ProseMirror p').first().boundingBox())!;
	await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
	await page.mouse.down();
	await page.mouse.move(start.x + 8, box.y + box.height / 2, { steps: 8 });
	await page.mouse.move(start.x + 2, box.y + box.height / 2, { steps: 4 });
	await page.mouse.up();
	await expect.poll(async () => (await runs(page))[0]).toMatch(/^bold ?:bold$/);
	expect((await state(page)).text.replace(/\s+/g, ' ').trim()).toBe('boldplain tail');
});

test('Ctrl+B in a header is refused with the reason', async ({ page }) => {
	page.on('dialog', (dialog) => void dialog.accept());
	await page.goto('/?framework=vanilla');
	await (
		await fileInput(page)
	).setInputFiles({
		name: 'multi.docx',
		mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
		buffer: await multiPageDocx(),
	});
	await expect(editor(page).locator('.ProseMirror').first()).toContainText('Page one intro');
	await editor(page).evaluate((element) => {
		const host = element as unknown as { documentModel: Record<string, unknown> };
		const protection = { edit: 'none', enforced: true, formatting: true };
		host.documentModel = { ...host.documentModel, protection };
	});
	await editor(page).getByRole('tab', { name: 'View', exact: true }).click();
	await editor(page).getByRole('button', { name: 'Print Layout', exact: true }).click();
	const header = editor(page).locator('.dve-print-page').first().locator('.dve-print-header');
	await expect(header).toContainText('Header text');
	await header.dblclick({ force: true });
	const story = header.locator('.dve-header-footer-editor .ProseMirror');
	await waitForEditorFocus(story);
	await page.keyboard.press('Control+A');
	await page.keyboard.press('Control+B');
	await expect(editor(page).getByRole('alert')).toHaveText(
		'Editing is restricted by document protection',
	);
	await expect(story.locator('strong, b')).toHaveCount(0);
	await page.keyboard.press('End');
	await page.keyboard.type(' Ltd');
	await expect(story).toContainText('Header text Ltd');
});

test('check boxes and F9 on a table of contents work', async ({ page }) => {
	const contentControl = { id: '5', level: 'inline', kind: 'checkbox', checked: false };
	await limited(page, {
		blocks: [
			{ type: 'paragraph', id: 'e', runs: [] },
			{ type: 'paragraph', id: 'h', style: 'Heading1', runs: [{ text: 'First' }] },
			{ type: 'paragraph', id: 'c', runs: [{ text: 'Done: ' }, { text: '☐', contentControl }] },
		],
	});
	const story = editor(page).locator('.ProseMirror').first();
	await story.locator('.dve-sdt[data-sdt-kind="checkbox"]').click();
	await expect(story).toContainText('☒');
	await story.locator('p').first().click();
	await editor(page).getByRole('tab', { name: 'References', exact: true }).click();
	await editor(page).getByLabel('Insert table of contents').first().selectOption('3');
	await expect.poll(async () => (await state(page)).text.match(/First/g)?.length).toBe(2);
	await story.getByText('First', { exact: true }).last().click();
	await page.keyboard.press('End');
	await page.keyboard.type(' chapter');
	await page.keyboard.press('Control+A');
	await page.keyboard.press('F9');
	await expect.poll(async () => (await state(page)).text.match(/First chapter/g)?.length).toBe(2);
	await expect(editor(page).getByRole('alert')).toHaveCount(0);
});
