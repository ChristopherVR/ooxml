import { expect, test } from '@playwright/test';
import { packProbe } from '../../src/core/docx/word-spacing-docs';
import { fileInput } from './helpers';

const text = (value: string, size: number) =>
	`<w:r><w:rPr><w:rFonts w:ascii="Courier New" w:eastAsia="MS Mincho"/><w:sz w:val="${size}"/></w:rPr><w:t>${value}</w:t></w:r>`;
const guide = (base: string, reading: string) =>
	'<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="rightVertical"/><w:hps w:val="16"/>' +
	'<w:hpsBaseText w:val="32"/><w:lid w:val="ja-JP"/></w:rubyPr>' +
	`<w:rt>${text(reading, 16)}</w:rt><w:rubyBase>${text(base, 32)}</w:rubyBase></w:ruby></w:r>`;

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: Print Layout stacks kana and turns Latin phonetic guides`, async ({
		page,
	}) => {
		const body = `<w:p>${guide('山', 'やま')}${text('L', 32)}${guide('AB', 'reading')}${text('R', 32)}</w:p>`;
		await page.goto(`/?framework=${framework}`);
		await (
			await fileInput(page)
		).setInputFiles({
			name: 'ruby.docx',
			mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
			buffer: Buffer.from(await packProbe(body, undefined, 15, false)),
		});
		const editor = page.locator('docx-editor');
		await expect(editor.locator('.ProseMirror')).toContainText('reading');
		await editor.getByRole('tab', { name: 'View', exact: true }).click();
		await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
		const sheet = editor.locator('.dve-canvas > .dve-print-pages .dve-print-page').first();
		const bounds = async (value: string) => {
			const glyph = sheet.getByText(value, { exact: true });
			await expect(glyph).toBeVisible();
			return glyph.evaluate((node) => {
				const range = document.createRange();
				range.selectNodeContents(node);
				const { x, y, width, height } = range.getBoundingClientRect();
				return { x, y, width, height };
			});
		};
		const base = await bounds('山');
		const first = await bounds('や');
		const second = await bounds('ま');
		expect(first.x).toBeGreaterThan(base.x);
		expect(second.x).toBeCloseTo(first.x, 0);
		expect(second.y).toBeGreaterThan(first.y);
		expect(second.x).toBeLessThan((await bounds('L')).x);
		const latin = await bounds('reading');
		expect(latin.x).toBeGreaterThan((await bounds('AB')).x);
		expect(latin.height).toBeGreaterThan(latin.width);
		expect(latin.x).toBeLessThan((await bounds('R')).x);
	});
}
