import { expect, test, type Locator } from '@playwright/test';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { newDocument, reveal } from './helpers';

// The fonts and sizes of #443. A missing font (Linux CI has none of them) falls back to another
// face; the check holds for any face, since it compares the drawn baseline with the layout's own.
const FONTS = [
	'Cambria',
	'Arial',
	'Century Gothic',
	'Calibri',
	'Times New Roman',
	'Garamond',
	'Tahoma',
];
const SIZES = [12, 11, 10];

/** How far (CSS px of the page) each line's text is drawn below the baseline the layout gave it. */
const baselineOffsets = (lines: Locator) =>
	lines.evaluateAll((elements) =>
		elements.map((line) => {
			const box = line.getBoundingClientRect();
			// Print Layout may be zoomed.
			const scale = box.height / parseFloat((line as HTMLElement).style.height);
			const expected = Number((line as HTMLElement).dataset.baseline);
			const span = [...line.querySelectorAll('span')].find((node) => node.textContent?.trim());
			// A zero-size inline-block sits on the baseline of the text it starts.
			const probe = document.createElement('span');
			probe.style.cssText = 'display:inline-block;width:0;height:0;position:static';
			span!.prepend(probe);
			const drawn = (probe.getBoundingClientRect().bottom - box.top) / scale;
			probe.remove();
			return { id: (line as HTMLElement).dataset.blockId!, offset: drawn - expected };
		}),
	);

test('Print Layout draws every line on the baseline the layout gave it (#443)', async ({
	page,
}) => {
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	await editor.evaluate(
		(element, { fonts, sizes }) => {
			const host = element as DocxEditorElement;
			host.documentModel = {
				...host.documentModel!,
				blocks: fonts.flatMap((fontFamily) =>
					sizes.map((fontSize) => ({
						type: 'paragraph' as const,
						id: `${fontFamily}-${fontSize}`,
						spacingAfterTwips: 0,
						lineSpacingTwips: 240,
						lineSpacingRule: 'auto' as const,
						runs: [{ text: 'Lorem ipsum dolor sit amet.', fontFamily, fontSize }],
					})),
				),
			} as unknown as NonNullable<typeof host.documentModel>;
		},
		{ fonts: FONTS, sizes: SIZES },
	);
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	const print = editor.getByRole('button', { name: 'Print Layout', exact: true });
	await reveal(editor, print);
	await print.click();
	const lines = editor.locator('.dve-print-line[data-baseline]');
	await expect(lines).toHaveCount(FONTS.length * SIZES.length);
	await page.evaluate(() => document.fonts.ready);
	// The browser rounds a font's ascent and descent at the size it draws, so check a zoom too.
	for (const zoom of [1, 1.5]) {
		await editor
			.locator('.dve-print-pages')
			.first()
			.evaluate((element, value) => {
				(element as HTMLElement).style.setProperty('--dve-zoom', String(value));
			}, zoom);
		for (const { id, offset } of await baselineOffsets(lines))
			expect(
				Math.abs(offset),
				`${id} at ${zoom * 100} %: drawn ${offset.toFixed(2)} px below the layout's baseline`,
			).toBeLessThan(0.5);
	}
});
