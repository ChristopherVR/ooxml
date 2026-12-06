import { expect, test } from '@playwright/test';
import {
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

test('draws picture borders, shapes, floats and canvases like Word in every view', async ({
	page,
}) => {
	await page.goto('/');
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

	await page.screenshot({ path: 'test-results/picture-look-editor.png' });
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	const printed = editor.locator('.dve-print-page');
	await expect(
		printed.locator('.dve-print-picture svg.dve-picture-frame path[stroke="#FF0000"]'),
	).toHaveCount(1);
	// The bordered picture's own paint and the canvas picture.
	await expect(printed.locator('svg image[href^="blob:"]')).toHaveCount(2);
	await page.screenshot({ path: 'test-results/picture-look.png' });
});
