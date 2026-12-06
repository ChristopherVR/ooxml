import { expect, test, type Locator, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { dialogByHeading, newDocument } from './helpers';

// The galleries are one shared custom element on the tab every binding mounts, so two bindings
// with different mounting paths cover it.
const FRAMEWORKS = ['vanilla', 'react'] as const;

const editorOf = (page: Page) => page.locator('docx-editor');

async function saveBytes(page: Page): Promise<Uint8Array> {
	const list = await editorOf(page).evaluate(async (element) =>
		Array.from(await (element as unknown as { saveBytes(): Promise<Uint8Array> }).saveBytes()),
	);
	return Uint8Array.from(list);
}

/** Opens the gallery `kind` (its trigger is named `name`) and picks the tile named `item`. */
async function pick(editor: Locator, kind: string, name: string, item: string): Promise<void> {
	const gallery = editor.locator(`office-ui-gallery[data-chart-gallery="${kind}"]`);
	await gallery.getByRole('button', { name, exact: true }).click();
	await gallery.getByRole('button', { name: item, exact: true }).click();
}

for (const framework of FRAMEWORKS) {
	test(`${framework}: Quick Layout, Change Colors and Chart Styles edit and save a chart`, async ({
		page,
	}) => {
		test.setTimeout(120_000);
		await page.setViewportSize({ width: 1600, height: 900 });
		await page.goto(`/?framework=${framework}`);
		await newDocument(page);
		const editor = editorOf(page);
		await editor.locator('.ProseMirror').click();

		await editor.getByRole('tab', { name: 'Insert', exact: true }).click();
		await editor.getByRole('button', { name: 'Insert chart', exact: true }).click();
		await dialogByHeading(editor, 'Insert Chart')
			.getByRole('button', { name: 'OK', exact: true })
			.click();
		const chart = editor.locator('.ProseMirror [data-docx-chart="1"]');
		await expect(chart).toHaveCount(1);
		await expect(editor.getByRole('tab', { name: 'Chart Design', exact: true })).toBeVisible();

		// Quick Layout 5 adds a data table under the plot.
		await pick(editor, 'layouts', 'Quick Layout', 'Layout 5');
		// Chart Styles pins the preset's colours on the series.
		await pick(editor, 'styles', 'Chart Styles', 'Pastel');
		// Change Colors recolours from the current palette.
		await pick(editor, 'colors', 'Change Colors', 'Monochromatic Palette 1');

		const bytes = await saveBytes(page);
		const zip = await JSZip.loadAsync(bytes);
		const part = await zip.file('word/charts/chart1.xml')!.async('string');
		expect(part).toContain('<c:dTable>');
		expect(part).toMatch(/<c:ser>[\s\S]*<a:srgbClr val="[0-9A-F]{6}"/u);

		// Undo takes the picks back one at a time.
		await chart.click();
		await page.keyboard.press('Control+z');
		await page.keyboard.press('Control+z');
		await page.keyboard.press('Control+z');
		const undone = await JSZip.loadAsync(await saveBytes(page));
		expect(await undone.file('word/charts/chart1.xml')!.async('string')).not.toContain(
			'<c:dTable>',
		);
	});
}
