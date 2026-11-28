import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import {
	createDocument,
	saveDocx,
	type DocumentModel,
} from '../../viewers/docx/packages/core/src/index';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { newDocument } from './helpers';

// #446: the host hands `<docx-editor>` the same font file it gives `exportDocxPdf`; the editor
// registers it before the first layout and breaks lines as the Node export does with that file.
const FAMILY = 'Host Fixture Serif';
const fontFile = () =>
	readFile(
		new URL(
			'../../src/core/docx/pdf-export/__fixtures__/fonts/NotoSerif-Regular.subset.ttf',
			import.meta.url,
		),
	);
const TEXT =
	'The quick brown fox jumps over the lazy dog while the editor measures every word with the ' +
	'font file the host supplied, so a narrow page wraps this paragraph at the same words as the ' +
	'PDF the same file produces, and the reader sees the lines the export will print.';

function hostFontDocument(): DocumentModel {
	const model = createDocument();
	model.blocks = [
		{ type: 'paragraph', id: 'p', runs: [{ text: TEXT, fontFamily: FAMILY, fontSize: 12 }] },
	];
	// A 3 in wide page with half-inch margins, so the paragraph wraps on several lines.
	model.page = {
		...model.page,
		width: 288,
		height: 576,
		marginTop: 48,
		marginRight: 48,
		marginBottom: 48,
		marginLeft: 48,
	};
	return model;
}

/** The text of each Print Layout line of the open document. */
const printLines = (page: import('@playwright/test').Page) =>
	page
		.locator('docx-editor .dve-print-page .dve-print-line')
		.evaluateAll((lines) => lines.map((line) => line.textContent!.trim()).filter(Boolean));

/**
 * The same document laid out in Node with the same file, as `exportDocxPdf` lays it out (the
 * built core, which the demo under test is built from too).
 */
async function nodeLines(data: Uint8Array): Promise<string[]> {
	const layout = (await import(
		'../../src/core/dist/docx/layout/index.mjs' as string
	)) as typeof import('../../src/core/dist/docx/layout/index');
	const pdf = (await import(
		'../../src/core/dist/docx/pdf-export/index.mjs' as string
	)) as typeof import('../../src/core/dist/docx/pdf-export/index');
	const result = layout.layoutDocumentModel(
		hostFontDocument(),
		pdf.createFontFileMeasurer([{ family: FAMILY, data }]),
	);
	return result.pages.flatMap((page) =>
		page.columns
			.flatMap((column) => column.blocks)
			.flatMap((block) =>
				block.kind === 'paragraph'
					? block.lines.map((line) =>
							line.fragments
								.map((fragment) => fragment.text)
								.join('')
								.trim(),
						)
					: [],
			),
	);
}

test('a host font file is measured before the first layout and breaks lines as the PDF export does', async ({
	page,
}) => {
	const data = new Uint8Array(await fontFile());
	const bytes = await saveDocx(hostFontDocument());
	await page.goto('/?framework=vanilla');
	await newDocument(page);
	const editor = page.locator('docx-editor');
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();

	// Without the file the family falls back, and the lines break elsewhere.
	await editor.evaluate(
		(element, file) => (element as DocxEditorElement).load(new Uint8Array(file)),
		[...bytes],
	);
	await expect(editor.locator('.dve-print-line').first()).toBeVisible();
	const fallback = await printLines(page);

	// The file is set, then the document loaded: the first layout already uses it.
	await editor.evaluate(
		async (element, [font, file, family]) => {
			const host = element as DocxEditorElement;
			host.fonts = [{ family: family as string, data: new Uint8Array(font as number[]) }];
			await host.load(new Uint8Array(file as number[]));
		},
		[[...data], [...bytes], FAMILY] as const,
	);
	const supplied = await printLines(page);
	const expected = await nodeLines(data);
	expect(supplied).toEqual(expected);
	expect(supplied).not.toEqual(fallback);
	expect(supplied.join(' ').replace(/\s+/g, ' ')).toBe(TEXT);

	// Removing the file lays the open document out again with the fallback, no reload needed.
	await editor.evaluate((element) => ((element as DocxEditorElement).fonts = null));
	await expect.poll(() => printLines(page)).toEqual(fallback);
	// And supplying it again brings the export's line breaks back.
	await editor.evaluate(
		(element, [font, family]) =>
			((element as DocxEditorElement).fonts = [
				{ family: family as string, data: new Uint8Array(font as number[]) },
			]),
		[[...data], FAMILY] as const,
	);
	await expect.poll(() => printLines(page)).toEqual(expected);
});
