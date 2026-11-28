import { expect, test, type Page } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { createWorkbook, putCell, saveXlsx } from 'ooxml-core/xlsx';
import { editor, newWorkbook, ribbon } from './helpers';

// #446: a host `FontFace` has no bytes to write into the print document as an `@font-face`
// rule, so Print Preview and Print add the host's own object to their frame's `FontFaceSet`,
// and the frame's text is drawn with it.
const FAMILY = 'Host Print Serif';
const TEXT = 'The quick brown fox jumps over the lazy dog';
const fontFile = () =>
	readFile(
		new URL(
			'../../src/core/docx/pdf-export/__fixtures__/fonts/NotoSerif-Regular.subset.ttf',
			import.meta.url,
		),
	);

async function workbookBytes(): Promise<number[]> {
	const workbook = createWorkbook();
	workbook.styles.push({ ...workbook.styles[0]!, font: { name: FAMILY, size: 20 } });
	putCell(workbook.sheets[0]!, 0, 0, { value: TEXT, styleId: workbook.styles.length - 1 });
	return [...(await saveXlsx(workbook))];
}

/**
 * Whether the text of the cell in `doc` is drawn with the host face: its width with the cell's
 * font stack differs from its width with that stack minus the host family, and the frame's own set
 * holds the host's `FontFace`.
 */
function drawnWithHostFace(doc: Document, family: string, text: string) {
	const cell = [...doc.querySelectorAll<HTMLElement>('td')].find((td) =>
		td.textContent?.includes(text),
	);
	if (!cell) return null;
	const width = () => {
		const range = doc.createRange();
		range.selectNodeContents(cell);
		return range.getBoundingClientRect().width;
	};
	const stack = cell.style.fontFamily;
	const withFace = width();
	cell.style.fontFamily = stack
		.split(',')
		.filter((name) => name.trim().replace(/^["']|["']$/g, '') !== family)
		.join(',');
	const withoutFace = width();
	cell.style.fontFamily = stack;
	const face = (window as unknown as { hostFace: FontFace }).hostFace;
	return {
		stack,
		inSet: [...doc.fonts].includes(face),
		withFace,
		withoutFace,
	};
}

type Drawn = { stack: string; inSet: boolean; withFace: number; withoutFace: number };
type Measure = (doc: Document | null, family: string, text: string) => Drawn | null;

async function supplyFontFace(page: Page, data: Buffer) {
	// The measurement runs in the page, on the preview and print frames' documents.
	await page.evaluate(`window.drawnWithHostFace = ${drawnWithHostFace.toString()}`);
	await editor(page).evaluate(
		async (node, [font, family]) => {
			const face = new FontFace(family as string, new Uint8Array(font as number[]));
			await face.load();
			(window as unknown as { hostFace: FontFace }).hostFace = face;
			(node as unknown as { fonts: unknown }).fonts = [face];
		},
		[[...data], FAMILY] as const,
	);
}

test('Print Preview and Print draw with a FontFace the host supplied', async ({ page }) => {
	await newWorkbook(page);
	await supplyFontFace(page, await fontFile());
	await editor(page).evaluate(
		(node, bytes) =>
			(node as unknown as { load(bytes: Uint8Array): Promise<void> }).load(new Uint8Array(bytes)),
		await workbookBytes(),
	);
	await ribbon(page).getByRole('tab', { name: 'Page Layout', exact: true }).click();
	await ribbon(page).locator('[data-command="page.preview"]').click();
	const preview = editor(page).locator('[data-dialog="print-preview"]');
	await expect(preview.frameLocator('iframe').locator('td', { hasText: TEXT })).toBeVisible();
	const measurePreview = () =>
		preview
			.locator('iframe')
			.evaluate(
				(frame, [family, text]) =>
					(window as unknown as { drawnWithHostFace: Measure }).drawnWithHostFace(
						(frame as HTMLIFrameElement).contentDocument,
						family,
						text,
					),
				[FAMILY, TEXT] as const,
			);
	await expect.poll(async () => (await measurePreview())?.inSet).toBe(true);
	const previewed = (await measurePreview())!;
	expect(previewed.stack).toContain(FAMILY);
	expect(Math.abs(previewed.withFace - previewed.withoutFace)).toBeGreaterThan(5);

	// Print: the hidden print frame holds the face too when it prints.
	await page.evaluate(
		([family, text]) => {
			const host = window as unknown as { drawnWithHostFace: Measure; printed?: Drawn | null };
			new MutationObserver((records, observer) => {
				for (const record of records)
					for (const node of record.addedNodes) {
						if (!(node instanceof HTMLIFrameElement) || !node.hasAttribute('aria-hidden')) continue;
						observer.disconnect();
						node.contentWindow!.print = () => {
							host.printed = host.drawnWithHostFace(node.contentDocument, family, text);
						};
					}
			}).observe(document.body, { childList: true });
		},
		[FAMILY, TEXT] as const,
	);
	await preview.getByRole('button', { name: 'Print', exact: true }).click();
	const printed = () =>
		page.evaluate(() => (window as unknown as { printed?: Drawn | null }).printed ?? null);
	await expect.poll(printed).not.toBeNull();
	const drawn = (await printed())!;
	expect(drawn.inSet).toBe(true);
	expect(Math.abs(drawn.withFace - drawn.withoutFace)).toBeGreaterThan(5);
	// The same face as the preview: it moves the width the same way. The preview is zoomed to fit,
	// and Linux Chromium hints advances to whole pixels at its size, so the ratios differ slightly.
	expect(Math.sign(drawn.withFace - drawn.withoutFace)).toBe(
		Math.sign(previewed.withFace - previewed.withoutFace),
	);
});
