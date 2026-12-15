import { expect, test, type Locator } from '@playwright/test';
import JSZip from 'jszip';
import {
	anchoredPicture,
	inlineGraphic,
	inlinePicture,
	picXml,
	picturePackage,
} from '../../src/core/docx/test-support/picture-package';
import { reopenDocument } from './helpers';

const RED_BORDER = '<a:ln w="38100"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>';
const OVAL = '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>';
const CANVAS_URI = 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas';

/** A floating picture behind the text, 200 px from the column's left edge. */
const behindText =
	'<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="2" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">' +
	'<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>1905000</wp:posOffset></wp:positionH>' +
	'<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
	'<wp:extent cx="1524000" cy="762000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>' +
	'<wp:docPr id="2" name="Behind"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
	picXml() +
	'</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';

const FRAMEWORKS = ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'];

async function savedXml(editor: Locator): Promise<string> {
	const bytes = Buffer.from(
		await editor.evaluate(async (node) =>
			Array.from(await (node as unknown as { saveBytes(): Promise<Uint8Array> }).saveBytes()),
		),
	);
	return (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
}

const BEVEL =
	'<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d><a:bevelT w="254000" h="254000"/></a:sp3d>';
const TIGHT =
	'<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="1"><wp:start x="0" y="0"/><wp:lineTo x="21600" y="10800"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight>';

for (const framework of FRAMEWORKS)
	test(`${framework}: draws picture borders, shapes, floats and canvases like Word in every view`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		const bytes = await picturePackage(
			`<w:p>${inlinePicture(RED_BORDER, '', { l: 38100, t: 38100, r: 38100, b: 31750 }).replace('<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', OVAL)}</w:p>` +
				`<w:p>${behindText}<w:r><w:t>Text over the picture behind it.</w:t></w:r></w:p>` +
				`<w:p>${inlineGraphic(CANVAS_URI, `<wpc:wpc><wpc:bg><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill></wpc:bg><wpc:whole/>${picXml().replace('<a:off x="0" y="0"/>', '<a:off x="254000" y="254000"/>')}</wpc:wpc>`)}</w:p>`,
		);
		await reopenDocument(page, 'pictures.docx', bytes);
		const editor = page.locator('docx-editor');
		const surface = editor.locator('.ProseMirror');

		// The editing surface: the oval picture in its frame with the border outside it.
		const frame = surface.locator('.dve-picture svg.dve-picture-frame').first();
		await expect(frame.locator('path[stroke="#FF0000"]')).toHaveCount(1);
		await expect(frame.locator('pattern image')).toHaveCount(1);
		// The floating picture sits behind the text, 200 px from the paragraph's left edge.
		const behind = surface.locator('.dve-picture.dve-float-behind');
		await expect(behind).toHaveCount(1);
		const offset = await behind.evaluate(
			(element) =>
				element.getBoundingClientRect().left - element.closest('p')!.getBoundingClientRect().left,
		);
		const zoom = await behind.evaluate(
			(element) => element.getBoundingClientRect().width / (element as HTMLElement).offsetWidth,
		);
		expect(offset / zoom).toBeCloseTo(200, 0);
		// The canvas picture points at its bytes.
		await expect(surface.locator('.dve-shape svg image[href^="blob:"]')).toHaveCount(1);

		await page.screenshot({ path: `test-results/picture-look-editor-${framework}.png` });
		await editor.getByRole('tab', { name: 'View', exact: true }).click();
		await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
		const printed = editor.locator('.dve-print-page');
		await expect(
			printed.locator('.dve-print-picture svg.dve-picture-frame path[stroke="#FF0000"]'),
		).toHaveCount(1);
		// The bordered picture's own paint and the canvas picture.
		await expect(printed.locator('svg image[href^="blob:"]')).toHaveCount(2);
		await page.screenshot({ path: `test-results/picture-look-${framework}.png` });
	});

test.describe('Picture Format on a wide window', () => {
	// Wide enough that the Picture Format tab keeps its Size group (Crop) unfolded.
	test.use({ viewport: { width: 2100, height: 950 } });
	for (const framework of FRAMEWORKS)
		test(`${framework}: bevels, Tight wrapping and crop handles on the editing surface`, async ({
			page,
		}) => {
			await page.goto(`/?framework=${framework}`);
			const bytes = await picturePackage(
				`<w:p>${inlinePicture(BEVEL)}</w:p>` +
					`<w:p>${anchoredPicture({ id: 3, h: ['column', 0], v: ['paragraph', 0], wrap: TIGHT })}<w:r><w:t>Text wraps around the triangle.</w:t></w:r></w:p>`,
			);
			await reopenDocument(page, 'pictures-3d.docx', bytes);
			const editor = page.locator('docx-editor');
			const surface = editor.locator('.ProseMirror');
			// The bevel is lit with PowerPoint's bevel filter.
			const bevelled = surface.locator('.dve-picture svg.dve-picture-frame').first();
			await expect(bevelled.locator('filter feDiffuseLighting')).not.toHaveCount(0);
			// Tight wrapping follows the authored polygon.
			const tight = surface.locator(
				'.dve-picture.dve-float-side-left, .dve-picture.dve-float-side-right',
			);
			await expect(tight).toHaveCount(1);
			expect(await tight.evaluate((element) => getComputedStyle(element).shapeOutside)).toContain(
				'polygon(',
			);
			// Crop: drag the right handle in, then Enter applies it.
			await bevelled.click();
			await editor.getByRole('tab', { name: 'Picture Format', exact: true }).click();
			await editor
				.locator('[data-ribbon-tab="picture-format"]')
				.getByRole('button', { name: 'Crop', exact: true })
				.click();
			const handle = editor.locator('.dve-crop-overlay .dve-crop-r');
			await expect(handle).toBeVisible();
			const box = (await handle.boundingBox())!;
			await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
			await page.mouse.down();
			await page.mouse.move(box.x + box.width / 2 - 40, box.y + box.height / 2, { steps: 4 });
			await page.mouse.up();
			await page.keyboard.press('Enter');
			await expect(editor.locator('.dve-crop-overlay')).toHaveCount(0);
			expect(await savedXml(editor)).toMatch(/<a:srcRect r="\d+"\/>/);
			await page.screenshot({ path: `test-results/picture-3d-crop-${framework}.png` });
		});
});
