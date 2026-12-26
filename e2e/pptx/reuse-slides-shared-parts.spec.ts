import { readFile } from 'node:fs/promises';

import { expect, test } from '@playwright/test';
import JSZip from 'jszip';

import { fixture, loadDeck, slideStage } from './support/deck';

/**
 * Reuse Slides takes what a slide shares with its whole deck: the definition of its table style and
 * the authors of its comments. A font whose licence forbids embedding stays behind with a notice.
 */
test.use({ viewport: { width: 375, height: 812 }, hasTouch: true, isMobile: true });

const STYLE = '{C0FFEE00-1111-2222-3333-444455556666}';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const TYPE = 'application/vnd.openxmlformats-officedocument.presentationml';
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';

function restrictedFont(): Uint8Array {
	const bytes = new Uint8Array(64);
	const view = new DataView(bytes.buffer);
	view.setUint32(0, 0x00010000);
	view.setUint16(4, 1);
	bytes.set(new TextEncoder().encode('OS/2'), 12);
	view.setUint32(20, 28);
	view.setUint32(24, 16);
	view.setUint16(36, 0x0002);
	return bytes;
}

async function brandedDeck(): Promise<Buffer> {
	const zip = await JSZip.loadAsync(await readFile(fixture('table-styling.pptx')));
	const edit = async (part: string, change: (xml: string) => string) =>
		zip.file(part, change(await zip.file(part)!.async('string')));
	const relate = (part: string, id: string, type: string, target: string) =>
		edit(part, (xml) =>
			xml.replace(
				'</Relationships>',
				`<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/></Relationships>`,
			),
		);
	await edit('ppt/tableStyles.xml', (xml) =>
		xml.replace(
			'</a:tblStyleLst>',
			`<a:tblStyle styleId="${STYLE}" styleName="Brand"><a:wholeTbl><a:tcTxStyle/><a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:srgbClr val="FF00AA"/></a:solidFill></a:fill></a:tcStyle></a:wholeTbl></a:tblStyle></a:tblStyleLst>`,
		),
	);
	await edit('ppt/slides/slide1.xml', (xml) =>
		xml
			.replace(/<a:tableStyleId>[^<]*/u, `<a:tableStyleId>${STYLE}`)
			.replace(
				'</p:spTree>',
				'<p:sp><p:nvSpPr><p:cNvPr id="91" name="Branded"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="508000" y="100000"/><a:ext cx="4000000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US"><a:latin typeface="Brand Sans"/></a:rPr><a:t>Branded</a:t></a:r></a:p></p:txBody></p:sp></p:spTree>',
			),
	);
	zip.file(
		'ppt/commentAuthors.xml',
		`<p:cmAuthorLst ${P}><p:cmAuthor id="0" name="Cid" initials="C" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>`,
	);
	zip.file(
		'ppt/comments/comment1.xml',
		`<p:cmLst ${P}><p:cm authorId="0" dt="2026-01-01T00:00:00.000" idx="1"><p:pos x="10" y="10"/><p:text>Check the colours</p:text></p:cm></p:cmLst>`,
	);
	zip.file('ppt/fonts/font1.fntdata', restrictedFont());
	const presentation = 'ppt/_rels/presentation.xml.rels';
	await relate(presentation, 'people', 'commentAuthors', 'commentAuthors.xml');
	await relate(presentation, 'font', 'font', 'fonts/font1.fntdata');
	await relate('ppt/slides/_rels/slide1.xml.rels', 'cm', 'comments', '../comments/comment1.xml');
	await edit('ppt/presentation.xml', (xml) =>
		xml.replace(
			'<p:defaultTextStyle>',
			'<p:embeddedFontLst><p:embeddedFont><p:font typeface="Brand Sans"/><p:regular r:id="font"/></p:embeddedFont></p:embeddedFontLst><p:defaultTextStyle>',
		),
	);
	await edit('[Content_Types].xml', (xml) =>
		xml.replace(
			'</Types>',
			`<Default Extension="fntdata" ContentType="application/x-fontdata"/><Override PartName="/ppt/commentAuthors.xml" ContentType="${TYPE}.commentAuthors+xml"/><Override PartName="/ppt/comments/comment1.xml" ContentType="${TYPE}.comments+xml"/></Types>`,
		),
	);
	return zip.generateAsync({ type: 'nodebuffer' });
}

test('reused slides keep their table style and comments, and a missing font is named', async ({
	page,
}, info) => {
	await loadDeck(page);
	const count = await page.evaluate(() => window.__pptxViewer.getSlides().length);
	await page
		.getByRole('navigation', { name: 'Editor actions' })
		.getByRole('button', { name: 'Insert' })
		.tap();
	await page
		.locator('pptx-ui-mobile-insert')
		.getByRole('button', { name: 'Reuse Slides', exact: true })
		.tap();
	const dialog = page.locator('office-ui-dialog[open]').filter({
		has: page.getByRole('heading', { name: 'Reuse Slides', exact: true }),
	});
	await dialog.locator('input[type=file]').setInputFiles({
		name: 'Brand.pptx',
		mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
		buffer: await brandedDeck(),
	});
	await dialog.getByRole('checkbox', { name: /^Slide 1\b/ }).check();
	await dialog.getByRole('button', { name: 'Insert', exact: true }).tap();
	await expect
		.poll(() => page.evaluate(() => window.__pptxViewer.getSlides().length))
		.toBe(count + 1);

	await expect(slideStage(page).getByText('Branded', { exact: true })).toBeVisible();
	await expect
		.poll(() =>
			slideStage(page)
				.locator('td')
				.evaluateAll((cells) => cells.map((cell) => getComputedStyle(cell).backgroundColor)),
		)
		.toContain('rgb(255, 0, 170)');
	const notice = page.getByTestId('pptx-compat-toast');
	await expect(notice).toContainText('Some embedded fonts of these slides were not taken along');
	await notice.getByText('Details').press('Enter');
	await expect(notice).toContainText('Brand Sans');
	await page.screenshot({ path: info.outputPath('reused.png') });

	const comments = await page.evaluate(() =>
		window.__pptxViewer
			.getSlides()
			.flatMap((slide) => slide.comments?.map(({ author, text }) => [author, text]) ?? []),
	);
	expect(comments).toContainEqual(['Cid', 'Check the colours']);
	const saved = await page.evaluate(async () => {
		const bytes = await window.__pptxViewer.getContent();
		let text = '';
		for (const byte of new Uint8Array(bytes)) text += String.fromCharCode(byte);
		return btoa(text);
	});
	const archive = await JSZip.loadAsync(saved, { base64: true });
	expect(await archive.file('ppt/tableStyles.xml')!.async('string')).toContain(STYLE);
	expect(await archive.file('ppt/commentAuthors.xml')!.async('string')).toContain('name="Cid"');
});
