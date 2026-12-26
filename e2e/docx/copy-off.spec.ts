import { expect, test, type Page } from '@playwright/test';
import type { DocxEditorElement } from 'docx-web-component';
import { newDocument, openSample } from './helpers';

const editor = (page: Page) => page.locator('docx-editor');
const surface = (page: Page) => editor(page).locator('.dve-paper > .ProseMirror');

/** Sets `customization.capabilities.copy`, the object every binding forwards as one prop. */
const setCopy = (page: Page, copy: boolean) =>
	editor(page).evaluate((node, allowed) => {
		(node as HTMLElement & { customization: unknown }).customization = allowed
			? null
			: { capabilities: { copy: false } };
	}, copy);

interface DragRecord {
	types: string[];
	text: string;
	html: string;
	refused: boolean;
	/** What a drop target outside the editor received, if the drop happened. */
	dropped?: string;
}
declare global {
	interface Window {
		lastDrag?: DragRecord | undefined;
	}
}

/**
 * Drags the selected first line with the mouse onto a drop zone outside the editor (standing in
 * for another application) and returns what its dragstart carried once every listener in the
 * editor ran (a window listener runs last), and what the drop zone received.
 */
async function dragSelection(page: Page): Promise<DragRecord | undefined> {
	await page.evaluate(() => {
		window.lastDrag = undefined;
		document.getElementById('drop-zone')?.remove();
		const zone = document.createElement('div');
		zone.id = 'drop-zone';
		zone.style.cssText =
			'position:fixed;right:0;bottom:0;width:120px;height:120px;z-index:2147483647;background:#ccc';
		zone.addEventListener('dragover', (event) => {
			event.preventDefault();
			event.dataTransfer!.dropEffect = 'copy';
		});
		zone.addEventListener('drop', (event) => {
			event.preventDefault();
			if (window.lastDrag) window.lastDrag.dropped = event.dataTransfer!.getData('text/plain');
		});
		document.body.append(zone);
		window.addEventListener(
			'dragstart',
			(event) => {
				const data = event.dataTransfer!;
				window.lastDrag = {
					types: [...data.types],
					text: data.getData('text/plain'),
					html: data.getData('text/html'),
					refused: event.defaultPrevented,
				};
			},
			{ once: true },
		);
	});
	const line = surface(page).locator('p').first();
	const box = (await line.boundingBox())!;
	const zone = (await page.locator('#drop-zone').boundingBox())!;
	await page.mouse.move(box.x + 12, box.y + box.height / 2);
	await page.mouse.down();
	await page.mouse.move(box.x + 40, box.y + box.height, { steps: 4 });
	await page.mouse.move(zone.x + zone.width / 2, zone.y + zone.height / 2, { steps: 8 });
	await page.mouse.up();
	return page.evaluate(() => window.lastDrag);
}

async function selectFirstLine(page: Page) {
	await surface(page).locator('p').first().click();
	await page.keyboard.press('Home');
	await page.keyboard.press('Shift+End');
}

test.describe('customization.capabilities.copy: false', () => {
	test('dragging selected text out of the document carries no text', async ({ page }) => {
		await openSample(page);
		await newDocument(page);
		await surface(page).click();
		await page.keyboard.type('Confidential words');
		await page.keyboard.press('Enter');
		await page.keyboard.type('Second line');

		// Control: with copy on, the drag carries the selection as text and HTML.
		await selectFirstLine(page);
		const open = await dragSelection(page);
		expect(open?.text).toContain('Confidential');
		expect(open?.html).toContain('Confidential');
		expect(open?.dropped).toContain('Confidential');
		await expect(surface(page)).toContainText('Confidential words');

		await setCopy(page, false);
		await selectFirstLine(page);
		const blocked = await dragSelection(page);
		// Either the drag is refused or it starts with only the editor's private type.
		expect(blocked?.text ?? '').toBe('');
		expect(blocked?.html ?? '').toBe('');
		expect(blocked?.dropped ?? '').toBe('');
		if (blocked && !blocked.refused)
			expect(blocked.types).toEqual(['application/x-ooxml-docx-drag']);
		await expect(surface(page)).toContainText('Confidential words');

		// Moving the selection inside the document still works: the editor keeps its own slice. A
		// loaded runner can miss the drop, which leaves the text where it was, so a missed move is made
		// again. Text that was lost can never reach the second line, so it still fails.
		const lines = surface(page).locator('p');
		await expect(async () => {
			await selectFirstLine(page);
			const from = (await lines.first().boundingBox())!;
			const to = (await lines.nth(1).boundingBox())!;
			await page.mouse.move(from.x + 12, from.y + from.height / 2);
			await page.mouse.down();
			await page.mouse.move(from.x + 40, from.y + from.height, { steps: 4 });
			await page.mouse.move(to.x + to.width - 2, to.y + to.height / 2, { steps: 8 });
			await page.mouse.up();
			await expect(lines.nth(1)).toContainText(/Second line.*Confidential/, { timeout: 2_000 });
		}).toPass({ timeout: 15_000 });
		await expect(surface(page)).toContainText('Confidential words');
	});

	test('Ctrl+C in the document puts nothing on the clipboard', async ({ page }) => {
		await page.context().grantPermissions(['clipboard-read', 'clipboard-write']);
		await openSample(page);
		await newDocument(page);
		await surface(page).click();
		await page.keyboard.type('Confidential words');
		await setCopy(page, false);
		await page.evaluate(() => navigator.clipboard.writeText('sentinel'));
		await page.keyboard.press('Control+A');
		await page.keyboard.press('Control+C');
		await page.keyboard.press('Control+X');
		await expect(surface(page)).toContainText('Confidential words');
		expect(await page.evaluate(() => navigator.clipboard.readText())).toBe('sentinel');

		// Control: with copy on, the same keys copy.
		await setCopy(page, true);
		await surface(page).click();
		await page.keyboard.press('Control+A');
		await page.keyboard.press('Control+C');
		await expect
			.poll(() => page.evaluate(() => navigator.clipboard.readText()))
			.toContain('Confidential words');
	});
});

test('File > Info property fields are read-only on a read-only document', async ({ page }) => {
	await openSample(page);
	await editor(page).evaluate((node) => ((node as DocxEditorElement).readOnly = true));
	await editor(page).locator('.dve-ribbon .file').click();
	await editor(page)
		.locator('.dve-backstage .item', { hasText: /^Info$/ })
		.click();
	for (const name of ['Title', 'Subject', 'Author', 'Tags', 'Comments']) {
		const field = editor(page).getByRole('textbox', { name, exact: true });
		await expect(field).toBeVisible();
		await expect(field).not.toBeEditable();
	}
	const title = editor(page).getByRole('textbox', { name: 'Title', exact: true });
	const before = await title.inputValue();
	await title.click();
	await page.keyboard.type('Changed');
	await page.keyboard.press('Tab');
	await expect(title).toHaveValue(before);
	expect(await editor(page).evaluate((node) => (node as DocxEditorElement).dirty)).toBe(false);
});
