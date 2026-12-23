// The border, effects, crop and turn of a picture, which a co-author's editor can put anything into.
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import type { InlineImage, Paragraph } from '../model';
import { pictureLookPaint } from '../picture-frame-svg';
import { inlinePicture, picturePackage } from '../test-support/picture-package';
import { drawingField } from './drawing-attributes';
import { checkedBlocks } from './story-data';

const red = { kind: 'srgb', value: 'FF0000', transforms: [] };
const line = { widthEmu: 9525, fill: { kind: 'solid', color: red } };
/** What converting it to text or to a number throws for. */
const odd = { toString: 1, valueOf: 1 };
const picture = {
	relId: 'rId1',
	partName: 'word/media/image1.png',
	contentType: 'image/png',
	widthPx: 160,
	heightPx: 80,
};
const holding = (image: object): Paragraph => ({
	type: 'paragraph',
	id: 'p',
	runs: [{ text: '', image: image as InlineImage }],
});
const checked = (image: object) => (checkedBlocks([holding(image)])[0] as Paragraph).runs[0]?.image;
/** The field as a view reads it from the picture's node. */
const read = (name: Parameters<typeof drawingField>[1], value: unknown) =>
	drawingField({ [name]: JSON.stringify(value) }, name);

describe("a co-author's picture", () => {
	it.each<[string, object]>([
		['effects that are no list', { effects: {} }],
		['effects that are text', { effects: '{}' }],
		['a border that is a list', { outline: [] }],
		['a shape without a name', { geometry: { adjustments: {} } }],
		['a crop that is a number', { pictureFill: 5 }],
		['a turn that is a number', { transform: 90 }],
		['a mat of nothing', { frameFill: { kind: 'solid' } }],
		['room around it on one side', { inlineEffectExtentPx: { left: 5 } }],
	])('keeps everything but %s', (_name, wrong) => {
		const good = { outline: line, geometry: { preset: 'ellipse' }, transform: { rotation: 5 } };
		const image = checked({ ...picture, ...good, ...wrong });
		const [name] = Object.keys(wrong) as [keyof InlineImage];
		const { [name]: _left, ...others } = { ...picture, ...good } as InlineImage;
		expect(image).toEqual(others);
	});

	it.each<[string, object]>([
		['an effect that is nothing', { effects: { effects: [null, { kind: 'glow', color: 5 }] } }],
		[
			'a border without a colour',
			{ outline: { widthEmu: odd, fill: { kind: 'solid' }, dash: odd } },
		],
		['a shape of odd numbers', { geometry: { preset: 'roundRect', adjustments: { adj: odd } } }],
		['odd colour effects', { pictureFill: { kind: 'picture', effects: [null, { kind: odd }] } }],
		['an odd camera', { picture3d: { scene: { cameraPreset: odd, cameraRotX: odd }, shape: 5 } }],
	])('is drawn when it has %s', (_name, wrong) => {
		const image = checked({ ...picture, outline: line, ...wrong });
		expect(JSON.stringify(pictureLookPaint(image!))).not.toMatch(/NaN|Infinity|\[object/);
	});

	it('loses only the wrong parts of its colour effects and its crop', () => {
		const grey = { kind: 'grayscale' };
		const tint = { kind: 'standard', name: 'duotone' };
		const fill = {
			kind: 'picture',
			crop: { cropLeft: 0.1, cropTop: odd },
			effects: [
				grey,
				5,
				{ kind: 'alphaModFix' },
				{ kind: 'alphaModFix', amount: 0.5 },
				{ kind: 'luminance', brightness: odd, contrast: 0.2 },
				{ ...tint, values: { hue: odd }, colors: [red, { kind: 'srgb' }] },
				{ kind: 'artistic', name: 'artisticBlur', radius: 5, unhandled: [odd, 'x'] },
				{ kind: 'unsupported', name: odd, sourceXml: '<a' },
			],
			layer: { partName: odd, contentType: 'image/png' },
			layout: { tile: { scaleX: odd, alignment: odd, flip: 'x' }, fillRect: { l: 0 }, dpi: odd },
			unsupportedPicture: [odd],
		};
		expect(read('pictureFill', fill)).toEqual({
			kind: 'picture',
			crop: { cropLeft: 0.1 },
			effects: [
				grey,
				{ kind: 'alphaModFix', amount: 0.5 },
				{ kind: 'luminance', contrast: 0.2 },
				{ ...tint, values: {}, colors: [red] },
				{ kind: 'artistic', name: 'artisticBlur', radius: 5, unhandled: ['x'] },
				{ kind: 'unsupported' },
			],
			layout: { tile: { flip: 'x' } },
			unsupportedPicture: [],
		});
	});

	it('keeps its first image without what cannot have been drawn into it', () => {
		const [layer, stroke] = [
			{ partName: 'word/media/image2.png', contentType: 'image/png' },
			{ x1: 0.1, y1: 0.1, x2: 0.2, y2: 0.2 },
		];
		const box = { left: 0.1, top: 0, right: 0, bottom: 0 };
		const wrong = {
			removal: { ...box, foregroundMarks: [stroke, null, { x1: 0 }], backgroundMarks: 5 },
			sharpen: odd,
			saturation: 0,
			artistic: { name: 'constructor', radius: 5 },
		};
		const removal = { ...box, foregroundMarks: [stroke] };
		const readLayer = (value: object) => read('pictureFill', { kind: 'picture', layer: value });
		expect(readLayer({ ...layer, ...wrong })).toEqual({
			kind: 'picture',
			layer: { ...layer, removal, saturation: 0 },
		});
		expect(readLayer({ ...layer, removal: { left: 0 } })).toEqual({ kind: 'picture', layer });
		expect(readLayer({ ...wrong, contentType: 'image/png' })).toEqual({ kind: 'picture' });
	});

	it('has as many colour effects as a file could, and they end', () => {
		const effects = (count: number) => ({
			kind: 'picture',
			effects: Array.from({ length: count }, () => ({ kind: 'grayscale' })),
		});
		expect(read('pictureFill', effects(1000))).toEqual(effects(1000));
		expect(read('pictureFill', effects(1001))).toEqual({ kind: 'picture' });
		let deep: object = {};
		for (let level = 0; level < 500; level++) deep = { deep };
		for (const name of ['pictureFill', 'effects', 'outline', 'geometry', 'transform'] as const)
			expect(read(name, { kind: 'picture', preset: 'rect', effects: [], deep })).toBeUndefined();
	});

	it('is none of these where an attribute is no JSON', () => {
		for (const effects of [undefined, null, '', '{', 5, odd])
			expect(drawingField({ effects }, 'effects')).toBeUndefined();
	});
});

it("leaves a file's own picture the very object it was", async () => {
	const look =
		'<a:solidFill><a:schemeClr val="bg1"/></a:solidFill>' +
		'<a:ln w="38100" cap="rnd"><a:solidFill><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:solidFill><a:prstDash val="dash"/><a:miter lim="800000"/></a:ln>' +
		'<a:effectLst><a:glow rad="101600"><a:srgbClr val="FFC000"/></a:glow><a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="tl" rotWithShape="0"><a:prstClr val="black"/></a:outerShdw><a:reflection blurRad="6350" stA="52000" endA="300" endPos="35000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/><a:softEdge rad="63500"/></a:effectLst>' +
		'<a:scene3d><a:camera prst="perspectiveRelaxed"><a:rot lat="100000" lon="0" rev="0"/></a:camera><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
		'<a:sp3d prstMaterial="metal"><a:bevelT w="63500" h="25400" prst="angle"/></a:sp3d>';
	const colours =
		'<a:lum bright="20000" contrast="-10000"/><a:duotone><a:prstClr val="black"/><a:srgbClr val="00FF00"/></a:duotone><a:alphaModFix amt="50000"/><a:fillOverlay blend="over"/>';
	const drawnIn =
		'<a14:imgEffect><a14:backgroundRemoval t="10000" b="90000" l="10000" r="90000"><a14:foregroundMark x1="20000" y1="20000" x2="30000" y2="30000"/></a14:backgroundRemoval></a14:imgEffect>' +
		'<a14:imgEffect><a14:artisticBlur radius="5"/></a14:imgEffect><a14:imgEffect><a14:sharpenSoften amount="25000"/></a14:imgEffect>';
	const first = `<a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"><a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a14:imgLayer r:embed="rId1">${drawnIn}</a14:imgLayer></a14:imgProps></a:ext></a:extLst>`;
	const run = inlinePicture(look, colours + first, { l: 38100, t: 38100, r: 38100, b: 31750 })
		.replace('<a:xfrm>', '<a:xfrm rot="5400000" flipH="1">')
		.replace('<a:stretch>', '<a:srcRect l="10000" b="5000"/><a:stretch>')
		.replace(
			'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>',
			'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 8000"/></a:avLst></a:prstGeom>',
		);
	const { model } = await loadDocx(await picturePackage(`<w:p>${run}</w:p>`));
	const block = JSON.parse(JSON.stringify(model.blocks[0])) as Paragraph;
	const image = block.runs[0]!.image!;
	expect(Object.keys(image)).toEqual(
		expect.arrayContaining([
			...['transform', 'inlineEffectExtentPx', 'pictureFill', 'effects', 'frameFill'],
			...['outline', 'geometry', 'picture3d'],
		]),
	);
	expect(image.pictureFill?.layer?.removal?.foregroundMarks).toHaveLength(1);
	expect((checkedBlocks([block])[0] as Paragraph).runs[0]!.image).toBe(image);
});
