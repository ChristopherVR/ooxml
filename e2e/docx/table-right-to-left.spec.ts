import { expect, test } from '@playwright/test';
import { clickInEditor, dialogByHeading, insertTableOfSize, newDocument } from './helpers';
import { savedDocument } from './saved-document';

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: a table turned round is drawn, edited and saved right to left`, async ({
		page,
	}) => {
		await page.setViewportSize({ width: 1500, height: 960 });
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		await insertTableOfSize(page, 2, 3);
		const editor = page.locator('docx-editor');
		const cells = editor.locator('.ProseMirror table').first().locator('td');
		await clickInEditor(cells.first().locator('p'));
		await page.keyboard.type('one');
		await editor.getByRole('tab', { name: 'Table Layout', exact: true }).click();
		await editor.getByRole('button', { name: 'Table properties', exact: true }).click();
		const dialog = dialogByHeading(editor, 'Table properties');
		await dialog.getByLabel('Table direction', { exact: true }).selectOption('rtl');
		await expect(dialog.getByLabel('Indent from right (inches)', { exact: true })).toBeVisible();
		await dialog.getByRole('button', { name: 'OK', exact: true }).click();
		await expect(dialog).toBeHidden();

		const leftOf = async (index: number) => (await cells.nth(index).boundingBox())!.x;
		expect(await leftOf(0)).toBeGreaterThan(await leftOf(1));
		expect(await leftOf(1)).toBeGreaterThan(await leftOf(2));

		await editor.getByRole('tab', { name: 'View', exact: true }).click();
		await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
		const drawn = editor.locator('.dve-print-pages .dve-print-cell');
		await expect(drawn).toHaveCount(6);
		const boxes = await drawn.evaluateAll((elements) =>
			elements.map((element) => ({
				text: element.textContent!.trim(),
				x: element.getBoundingClientRect().x,
			})),
		);
		expect(boxes.find(({ text }) => text.startsWith('one'))!.x).toBeCloseTo(
			Math.max(...boxes.map(({ x }) => x)),
			0,
		);

		expect((await savedDocument(page, `rtl-${framework}.docx`)).xml).toContain('<w:bidiVisual/>');
	});
