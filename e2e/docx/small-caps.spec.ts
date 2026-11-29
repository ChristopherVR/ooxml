import { expect, test, type Page } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { reopenDocument } from './helpers';

const fixtures = new URL(
	'../../src/core/docx/layout/fixtures/word-layout-reports/',
	import.meta.url,
);

/** The last word of each line of page 1 in Print Layout, and the line's drawn width (pt). */
async function lines(page: Page, name: string): Promise<{ last: string; widthPt: number }[]> {
	await page.setViewportSize({ width: 1400, height: 900 });
	await page.goto('/?framework=vanilla');
	await reopenDocument(page, `${name}.docx`, await readFile(new URL(`${name}.docx`, fixtures)));
	const editor = page.locator('docx-editor');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	const layout = editor.getByRole('combobox', { name: 'Layout view', exact: true });
	await layout.selectOption('print');
	await expect(layout).toHaveValue('print');
	await expect(editor.locator('.dve-print-page .dve-print-line').first()).toContainText('orem');
	return editor
		.locator('.dve-print-page')
		.first()
		.evaluate((sheet) => {
			const scale = sheet.getBoundingClientRect().width / (sheet as HTMLElement).offsetWidth;
			return [...sheet.querySelectorAll<HTMLElement>('.dve-print-line')]
				.filter((line) => (line.textContent ?? '').trim())
				.map((line) => {
					const spans = [...line.querySelectorAll<HTMLElement>(':scope > span')];
					const left = Math.min(...spans.map((span) => span.getBoundingClientRect().left));
					// The text ends where its last letter does, not at the trailing space.
					const text = (line.textContent ?? '').trimEnd();
					const last = spans.at(-1)!;
					const range = document.createRange();
					range.selectNodeContents(last);
					const right = range.getBoundingClientRect().right;
					return {
						last: text.split(' ').at(-1)!,
						widthPt: (((right - left) / scale) * 72) / 96,
						trailing: text.length,
					};
				})
				.map(({ last, widthPt }) => ({ last, widthPt }));
		});
}

test('small caps are capitals at 0.8 of the size, like Word (#450)', async ({ page }) => {
	const small = await lines(page, 'issue-450-small-caps');
	// Word 16: 4 + 4 lines, ending as its PDF does (Arial, then Times New Roman).
	expect(small.map(({ last }) => last)).toEqual([
		...['tempor', 'nostrud', 'irure', 'pariatur'],
		...['incididunt', 'exercitation', 'in', 'pariatur'],
	]);
	// Each line's letters are as wide as in Word 16's PDF (pt), which draws the 11 pt lowercase
	// letters at 9 pt (0.8 of the size on a half point), not 8.8: Arial, then Times New Roman. The
	// browser lays text out within a pixel or so of Word's exact advances.
	const word = [410.98, 422.94, 447.49, 450.63, 451.4, 435.06, 416.72, 396.35];
	small.forEach(({ widthPt }, index) => expect(Math.abs(widthPt - word[index]!)).toBeLessThan(3));
});

test('the same text without small caps breaks as before (#450 control)', async ({ page }) => {
	const plain = await lines(page, 'issue-450-small-caps-off-control');
	expect(plain.map(({ last }) => last)).toEqual([
		...['ut', 'ullamco', 'in', 'pariatur'],
		...['et', 'aliquip', 'dolore', 'pariatur'],
	]);
});

test('small caps pieces are drawn as capitals, whatever the font has (#450)', async ({ page }) => {
	await lines(page, 'issue-450-small-caps');
	const drawn = await page
		.locator('docx-editor .dve-print-line')
		.first()
		.evaluate((line) => {
			const span = line.querySelector<HTMLElement>(':scope > span')!;
			const piece = span.querySelector<HTMLElement>('.dve-small-caps')!;
			return {
				variant: getComputedStyle(span).fontVariantCaps,
				sizes: [getComputedStyle(span).fontSize, getComputedStyle(piece).fontSize],
				transform: getComputedStyle(piece).textTransform,
				text: span.textContent!.slice(0, 5),
			};
		});
	// 11 pt (14.6667 px) text, its lowercase letters at 9 pt (12 px).
	expect(drawn).toEqual({
		variant: 'normal',
		sizes: ['14.6667px', '12px'],
		transform: 'uppercase',
		text: 'lorem',
	});
});

test('the editing view draws small caps the same way (#450)', async ({ page }) => {
	await lines(page, 'issue-450-small-caps');
	const editor = page.locator('docx-editor');
	await editor.getByRole('combobox', { name: 'Layout view', exact: true }).selectOption('draft');
	const drawn = await editor.locator('.dve-paper .ProseMirror').evaluate((root) => {
		const piece = root.querySelector<HTMLElement>('.dve-small-caps')!;
		return {
			size: getComputedStyle(piece).fontSize,
			parentSize: getComputedStyle(piece.parentElement!).fontSize,
			transform: getComputedStyle(piece).textTransform,
			// The source text is untouched.
			text: root.textContent!.slice(0, 11),
		};
	});
	expect(drawn.size).toBe('12px');
	expect(drawn.transform).toBe('uppercase');
	expect(drawn.text).toBe('lorem ipsum');
});
