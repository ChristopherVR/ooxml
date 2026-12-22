import { expect, test } from '@playwright/test';
import { newDocument } from './helpers';

test.use({ viewport: { width: 2100, height: 950 } });

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'])
	test(`${framework}: Check Accessibility lists findings and checks again after an edit`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = page.locator('docx-editor');
		await editor.locator('.ProseMirror').click();
		await page.keyboard.type('Pale harbour lights');
		await editor.getByRole('tab', { name: 'Review', exact: true }).click();
		await editor.getByRole('button', { name: 'Check Accessibility', exact: true }).click();
		const pane = editor.getByRole('complementary', { name: 'Accessibility' });
		await expect(pane).toBeVisible();
		await expect(pane.locator('[data-severity="tip"]')).toContainText('No heading styles');
		// A heading style clears the tip once the pane checks again.
		await editor.locator('.ProseMirror').click();
		await editor.getByRole('tab', { name: 'Home', exact: true }).click();
		await editor.locator('.style-tile[data-style-id="Heading1"]').click();
		await expect(pane.getByRole('status')).toContainText('No accessibility issues found');
		// A finding in a header names its place and opens the header's editor.
		await editor.evaluate((element) => {
			const host = element as HTMLElement & {
				documentModel: Record<string, unknown> & { blocks: { id: string }[] };
			};
			const { blocks } = host.documentModel;
			host.documentModel = {
				...host.documentModel,
				sections: [
					{
						type: 'nextPage',
						orientation: 'portrait',
						pageWidthTwips: 12240,
						pageHeightTwips: 15840,
						marginTopTwips: 1440,
						marginLeftTwips: 1440,
						marginRightTwips: 1440,
						marginBottomTwips: 1440,
						columns: { count: 1, equalWidth: true },
						endsAtBlockId: blocks.at(-1)!.id,
						headers: {
							default: {
								partName: 'word/header1.xml',
								blocks: [
									{
										type: 'paragraph',
										id: 'h1',
										runs: [{ text: 'Faint words', color: '#dddddd' }],
									},
								],
							},
						},
					},
				],
			};
		});
		const finding = pane.locator('[data-severity="warning"]').first();
		await expect(finding).toContainText('Header');
		await pane.getByRole('button', { name: 'Close' }).press('Escape');
		await expect(pane).toBeHidden();
	});
