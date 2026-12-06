import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { fileInput } from './helpers';
import { createDocument, saveDocx } from '../../viewers/docx/packages/core/src';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';

/**
 * A paragraph shaded with Accent 2, darker (`themeFillShade` 56), and a run underlined in
 * Accent 1, lighter (`themeTint` 5B), both with a stale magenta cache. Word 16 caches 582807 and
 * BCCCEA for them in the Office theme (`docx/__fixtures__/word-theme-tints.json`).
 */
async function themedDocument(): Promise<Buffer> {
	const zip = await JSZip.loadAsync(
		await saveDocx({
			...createDocument(),
			blocks: [{ type: 'paragraph', id: 'theme', runs: [{ text: 'Shaded' }] }],
		}),
	);
	const path = 'word/document.xml';
	zip.file(
		path,
		(await zip.file(path)!.async('string')).replace(
			/<w:body>.*<w:sectPr/s,
			'<w:body><w:p><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="FF00FF" w:themeFill="accent2" w:themeFillShade="56"/></w:pPr><w:r><w:t>Shaded</w:t></w:r></w:p><w:p><w:r><w:rPr><w:u w:val="single" w:color="FF00FF" w:themeColor="accent1" w:themeTint="5B"/></w:rPr><w:t>Underlined</w:t></w:r></w:p><w:sectPr',
		),
	);
	zip.file(
		'word/theme/theme1.xml',
		await readFile(new URL('./support/word-theme-native.xml', import.meta.url)),
	);
	zip.file(
		'word/_rels/document.xml.rels',
		(
			(await zip.file('word/_rels/document.xml.rels')?.async('string')) ??
			'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
		).replace(
			'</Relationships>',
			'<Relationship Id="rIdNativeTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>',
		),
	);
	zip.file(
		'[Content_Types].xml',
		(await zip.file('[Content_Types].xml')!.async('string')).replace(
			'</Types>',
			'<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>',
		),
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

const isGrey = (value: string) => {
	const [r, g, b] = value.match(/\d+/g)!.map(Number);
	return r === g && g === b;
};

for (const framework of ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid']) {
	test(`${framework}: theme-coloured shading and underlines follow the document theme`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		await (
			await fileInput(page)
		).setInputFiles({
			name: 'themed.docx',
			mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
			buffer: await themedDocument(),
		});
		const editor = page.locator('docx-editor');
		const surface = editor.locator('.ProseMirror').first();
		const shaded = surface.locator('p', { hasText: 'Shaded' });
		const underlined = surface.locator('p', { hasText: 'Underlined' }).locator('span').last();
		await expect(shaded).toHaveCSS('background-color', 'rgb(88, 40, 7)');
		await expect(underlined).toHaveCSS('text-decoration-color', 'rgb(188, 204, 234)');

		await editor.getByRole('tab', { name: 'Design', exact: true }).click();
		await editor.getByRole('button', { name: 'Colors', exact: true }).click();
		await editor
			.getByRole('menu', { name: 'Colors', exact: true })
			.getByRole('menuitemradio', { name: 'Grayscale', exact: true })
			.click();
		await expect
			.poll(async () => isGrey(await shaded.evaluate((p) => getComputedStyle(p).backgroundColor)))
			.toBe(true);
		await expect
			.poll(async () =>
				isGrey(await underlined.evaluate((span) => getComputedStyle(span).textDecorationColor)),
			)
			.toBe(true);

		await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
		const frame = editor.locator('.dve-print-paragraph-frame').first();
		await expect
			.poll(async () => isGrey(await frame.evaluate((el) => getComputedStyle(el).backgroundColor)))
			.toBe(true);

		const bytes = await editor.evaluate(async (element) =>
			Array.from(new Uint8Array(await (await (element as DocxEditorElement).save()).arrayBuffer())),
		);
		const xml = await (
			await JSZip.loadAsync(new Uint8Array(bytes))
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml).toContain('w:themeFill="accent2" w:themeFillShade="56"');
		expect(xml).toContain('w:themeColor="accent1" w:themeTint="5B"');
	});
}
