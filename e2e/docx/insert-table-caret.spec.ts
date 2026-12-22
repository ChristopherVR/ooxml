import { expect, test } from '@playwright/test';
import { insertTableOfSize, newDocument } from './helpers';

for (const view of ['Draft', 'Print Layout'] as const) {
	test(`a new table takes the caret in its first cell and leaves a paragraph below it (${view})`, async ({
		page,
	}) => {
		const errors: string[] = [];
		page.on('pageerror', (error) => errors.push(error.message));
		await page.goto('/?framework=vanilla');
		await newDocument(page);
		const editor = page.locator('docx-editor');
		await editor.getByRole('tab', { name: 'View', exact: true }).click();
		await editor.getByRole('button', { name: view, exact: true }).click();
		await insertTableOfSize(page, 3, 3);
		await page.keyboard.type('first');
		await page.keyboard.press('Control+End');
		await page.keyboard.type('after');
		// What the document holds, whichever surface shows it.
		const blocks = () =>
			editor.evaluate((node) => {
				type Block = {
					type: string;
					runs?: { text: string }[];
					rows?: { paragraphs: Block[] }[][];
				};
				const text = (block: Block) => (block.runs ?? []).map((run) => run.text).join('');
				const { blocks } = (node as unknown as { documentModel: { blocks: Block[] } })
					.documentModel;
				return blocks.map((block) =>
					block.type === 'table'
						? block.rows!.map((row) => row.map((cell) => cell.paragraphs.map(text).join()))
						: text(block),
				);
			});
		await expect.poll(blocks).toEqual([
			[
				['first', '', ''],
				['', '', ''],
				['', '', ''],
			],
			'after',
		]);
		expect(errors).toEqual([]);
	});
}
