import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx, saveDocx, type Paragraph } from './index';
import { createFakeMeasurer, layoutDocumentModel } from './layout/index';
import { resolvePictureLook } from './picture-look';
import { pictureFrameSvg } from './picture-frame-svg';
import { at } from './test-support/access';
import {
	inlineGraphic,
	inlinePicture,
	picXml,
	picturePackage,
} from './test-support/picture-package';

const RED_BORDER = '<a:ln w="38100"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>';
const GLOW = '<a:effectLst><a:glow rad="101600"><a:srgbClr val="FFC000"/></a:glow></a:effectLst>';
const CANVAS_URI = 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas';
const GROUP_URI = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';

function firstObject(model: Parameters<typeof layoutDocumentModel>[0]) {
	const page = at(layoutDocumentModel(model, createFakeMeasurer()).pages, 0);
	const block = at(at(page.columns, 0).blocks, 0);
	if (block.kind !== 'paragraph') throw new Error('Expected a paragraph');
	const fragment = at(block.lines, 0).fragments.find((item) => item.object);
	return { block, fragment, object: fragment?.object };
}

async function firstImage(body: string) {
	const { model } = await loadDocx(await picturePackage(`<w:p>${body}</w:p>`));
	return { model, image: at((at(model.blocks, 0) as Paragraph).runs, 0).image! };
}

describe('picture border, outline shape and effects', () => {
	it('reads the border and the outline shape of pic:spPr', async () => {
		const { image } = await firstImage(
			inlinePicture(RED_BORDER).replace(
				'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>',
				'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 8000"/></a:avLst></a:prstGeom>',
			),
		);
		expect(image.outline).toMatchObject({ widthEmu: 38100, fill: { kind: 'solid' } });
		expect(image.geometry).toEqual({ preset: 'roundRect', adjustments: { adj: 8000 } });
	});

	it('keeps no border for a line without a fill and no shape for a rectangle', async () => {
		const { image } = await firstImage(inlinePicture('<a:ln w="9525"><a:noFill/></a:ln>'));
		expect(image.outline).toBeUndefined();
		expect(image.geometry).toBeUndefined();
	});

	it("reserves an inline picture's effect extent in its line, as Word does", async () => {
		// Word 16 PDF: a 3 pt border moves the picture 3 pt right of the margin (75 pt, not 72 pt).
		const { model, image } = await firstImage(
			inlinePicture(RED_BORDER, '', { l: 38100, t: 38100, r: 38100, b: 31750 }),
		);
		expect(image.inlineEffectExtentPx).toEqual({ left: 4, top: 4, right: 4, bottom: 31750 / 9525 });
		const { fragment, object } = firstObject(model);
		// The line reserves the extents beside the picture, which is drawn inside them.
		expect(object?.inlinePictureFrame).toMatchObject({ left: 4, right: 4 });
		expect(fragment?.widthPx).toBeCloseTo(160 + 8);
	});

	it('resolves the border, glow, soft edge, reflection and baked colour effects', async () => {
		const { image } = await firstImage(
			inlinePicture(
				RED_BORDER +
					'<a:effectLst><a:glow rad="101600"><a:srgbClr val="FFC000"/></a:glow><a:reflection blurRad="6350" stA="52000" endA="300" endPos="35000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/><a:softEdge rad="63500"/></a:effectLst>',
				'<a:grayscl/><a:lum bright="70000" contrast="-70000"/>',
			),
		);
		const look = resolvePictureLook(image);
		expect(look?.outline).toMatchObject({ hex: '#FF0000', widthPx: 4, join: 'round' });
		expect(look?.glow).toMatchObject({ hex: '#FFC000', radiusPx: 101600 / 9525 });
		expect(look?.softEdgePx).toBeCloseTo(63500 / 9525);
		expect(look?.reflection).toMatchObject({ startAlpha: 0.52, endPosition: 0.35, scaleY: 1 });
		expect(look?.recolor).toEqual({ grayscale: true, brightness: 0.7, contrast: -0.7 });
	});

	it('draws a framed picture as SVG with its border outside the picture', async () => {
		const { image } = await firstImage(inlinePicture(RED_BORDER + GLOW));
		const svg = pictureFrameSvg(image, undefined, 'frame');
		expect(svg).toContain('fill="url(#frame-picture)"');
		// The border's path is the picture grown by its width, moved back by half of it.
		expect(svg).toContain('transform="translate(-2 -2)"');
		expect(svg).toContain('stroke="#FF0000"');
		expect(svg).toContain('filter="url(#frame-effects)"');
		expect(pictureFrameSvg({ widthPx: 10, heightPx: 10 }, undefined, 'plain')).toBeUndefined();
	});

	it('reads a bevel and a turned camera, and frames the picture for them', async () => {
		const { image } = await firstImage(
			inlinePicture(
				'<a:scene3d><a:camera prst="perspectiveRelaxed"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d><a:bevelT w="254000" h="254000"/></a:sp3d>',
			),
		);
		expect(image.picture3d).toMatchObject({
			scene: { cameraPreset: 'perspectiveRelaxed', lightRigType: 'threePt' },
			shape: { bevelTopType: 'circle', bevelTopWidth: 254000 },
		});
		expect(pictureFrameSvg(image, undefined, 'frame')).toContain('fill="url(#frame-picture)"');
		// A flat front camera without a bevel changes nothing.
		const flat = await firstImage(
			inlinePicture(
				'<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>',
			),
		);
		expect(flat.image.picture3d).toBeUndefined();
	});

	it('resolves an inner shadow', async () => {
		const { image } = await firstImage(
			inlinePicture(
				'<a:effectLst><a:innerShdw blurRad="63500" dist="50800" dir="13500000"><a:prstClr val="black"><a:alpha val="50000"/></a:prstClr></a:innerShdw></a:effectLst>',
			),
		);
		expect(resolvePictureLook(image)?.innerShadow).toMatchObject({
			color: '#000000',
			opacity: 0.5,
			blur: 63500 / 9525,
		});
	});

	it('saves a bordered picture with effects unchanged', async () => {
		const bytes = await picturePackage(
			`<w:p>${inlinePicture(RED_BORDER + GLOW, '<a:grayscl/>')}</w:p>`,
		);
		const { model } = await loadDocx(bytes);
		const saved = await saveDocx(model);
		const xml = await new JSZip()
			.loadAsync(saved)
			.then((zip) => zip.file('word/document.xml')!.async('string'));
		expect(xml).toContain(
			'<a:ln w="38100"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>',
		);
		expect(xml).toContain('<a:glow rad="101600">');
		expect(xml).toContain('<a:grayscl/>');
	});
});

describe('pictures in drawing groups and canvases', () => {
	const canvas =
		'<wpc:wpc><wpc:bg><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></wpc:bg><wpc:whole/>' +
		picXml(RED_BORDER).replace('<a:off x="0" y="0"/>', '<a:off x="254000" y="254000"/>') +
		'</wpc:wpc>';

	it('draws a picture in a Word drawing canvas, with the canvas background', async () => {
		const { model, image } = await firstImage(inlineGraphic(CANVAS_URI, canvas));
		const children = image.shape?.groupChildren ?? [];
		expect(image.unsupported).toBe('Drawing canvas');
		expect(image.shape?.groupExtent).toEqual({ xPx: 0, yPx: 0, widthPx: 300, heightPx: 160 });
		expect(children[0]?.shape?.fill).toMatchObject({ kind: 'solid' });
		expect(children[1]).toMatchObject({
			xPx: 254000 / 9525,
			picture: { partName: 'word/media/image1.png', outline: { widthEmu: 38100 } },
		});
		// Drawn, so not reported as a placeholder.
		expect(model.warnings.join(' ')).not.toContain('placeholder');
	});

	it('draws a picture inside a wpg group with its part as the image source', async () => {
		const group =
			'<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2857500" cy="1524000"/><a:chOff x="0" y="0"/><a:chExt cx="2857500" cy="1524000"/></a:xfrm></wpg:grpSpPr>' +
			picXml() +
			'<wps:wsp><wps:cNvPr id="3" name="Rect"/><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="1905000" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></wpg:wgp>';
		const { model, image } = await firstImage(inlineGraphic(GROUP_URI, group));
		expect(
			image.shape?.groupChildren?.map((child) => (child.picture ? 'picture' : 'shape')),
		).toEqual(['picture', 'shape']);
		const { object } = firstObject(model);
		expect(object?.chart?.svg).toContain('href="docx-part:word/media/image1.png"');
	});

	it('saves a canvas holding a picture as it was read', async () => {
		const bytes = await picturePackage(`<w:p>${inlineGraphic(CANVAS_URI, canvas)}</w:p>`);
		const saved = await saveDocx((await loadDocx(bytes)).model);
		const xml = await new JSZip()
			.loadAsync(saved)
			.then((zip) => zip.file('word/document.xml')!.async('string'));
		expect(xml).toContain('<wpc:bg><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></wpc:bg>');
		expect(xml).toContain('<a:off x="254000" y="254000"/>');
	});
});
