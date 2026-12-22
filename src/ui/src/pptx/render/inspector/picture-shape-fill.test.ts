import type { PptxElement } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { formatEditPatch, planFormatFanOut } from './format-fan-out';
import { isPictureFilledShape, shapeFillStyleOf } from './picture-shape-fill';
import { shapeFillPatch } from './shape-fill-actions';
import { pictureFillModeChange } from './shape-fill-picture-fields';

const shape = (more: object = {}): PptxElement =>
	({
		id: 'a',
		type: 'picture',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		shapeStyle: { fillMode: 'image' },
		rawXml: { 'p:nvSpPr': {}, 'p:spPr': { 'a:blipFill': {} } },
		...more,
	}) as unknown as PptxElement;

describe('the Fill section of a picture-filled shape', () => {
	it('reads the element tile or stretch as the style the fields edit', () => {
		expect(shapeFillStyleOf(shape({ tileScaleX: 0.5, tileAlignment: 'ctr' }))).toMatchObject({
			fillMode: 'image',
			fillImageMode: 'tile',
			fillImageLayout: { tileScaleX: 0.5, tileAlignment: 'ctr' },
		});
		expect(shapeFillStyleOf(shape({ fillRectLeft: 0.1 }))).toMatchObject({
			fillImageMode: 'stretch',
			fillImageLayout: { fillRectLeft: 0.1 },
		});
	});

	it('leaves a real picture and an ordinary shape to their own style', () => {
		const picture = shape({ rawXml: { 'p:nvPicPr': {} } });
		expect(isPictureFilledShape(picture)).toBe(false);
		expect(shapeFillStyleOf(picture)).toEqual({ fillMode: 'image' });
	});

	it('writes a switch to tile onto the element and clears the stretch offsets', () => {
		const element = shape({ fillRectLeft: 0.1 });
		const patch = formatEditPatch(element, {
			shapeStyle: pictureFillModeChange(shapeFillStyleOf(element), 'tile'),
		});
		expect(patch).toMatchObject({ tileScaleX: 1, tileScaleY: 1, tileAlignment: 'tl' });
		expect('fillRectLeft' in patch && patch.fillRectLeft).toBeUndefined();
		expect(patch).not.toHaveProperty('shapeStyle');
	});

	it('leaves a mark of a switch to stretch that a room keeps', () => {
		const element = shape({ tileScaleX: 1, tileScaleY: 1 });
		const patch = formatEditPatch(element, {
			shapeStyle: pictureFillModeChange(shapeFillStyleOf(element), 'stretch'),
		});
		expect(patch).toMatchObject({ fillRectLeft: 0 });
		expect('tileScaleX' in patch && patch.tileScaleX).toBeUndefined();
	});

	it('takes the edit to the other shapes of a selection', () => {
		const element = shape({ tileScaleX: 1 });
		const other = shape({ id: 'b' });
		const plain = shape({ id: 'c', type: 'shape', rawXml: undefined });
		const patch = formatEditPatch(element, {
			shapeStyle: { fillImageLayout: { tileScaleX: 2 } },
		});
		const plan = planFormatFanOut(element, patch, [element, other, plain]);
		expect(plan.map((entry) => entry.id)).toEqual(['b', 'c']);
		expect(plan[0]!.patch).toMatchObject({ tileScaleX: 2 });
		expect(plan[1]!.patch).toMatchObject({
			shapeStyle: { fillImageLayout: { tileScaleX: 2 } },
		});
	});

	const NEW_PICTURE = 'data:image/png;base64,AAAA';
	const choose = (element: PptxElement) =>
		formatEditPatch(element, {
			shapeStyle: shapeFillPatch(shapeFillStyleOf(element), { type: 'imageUrl', url: NEW_PICTURE }),
		});

	it('replaces the picture and keeps its tile, crop and effects', () => {
		const element = shape({
			imageData: 'data:image/png;base64,OLD=',
			imagePath: 'ppt/media/image1.png',
			svgPath: 'ppt/media/image2.svg',
			tileScaleX: 0.5,
			tileAlignment: 'ctr',
			cropLeft: 0.2,
			imageEffects: { grayscale: true },
		});
		const next = { ...element, ...choose(element) } as unknown as Record<string, unknown>;
		expect(next).toMatchObject({
			imageData: NEW_PICTURE,
			imageDataEdited: true,
			tileScaleX: 0.5,
			tileAlignment: 'ctr',
			cropLeft: 0.2,
			imageEffects: { grayscale: true },
		});
		expect(next.imagePath).toBeUndefined();
		expect(next.svgPath).toBeUndefined();
		expect((next.shapeStyle as { fillImageUrl?: string }).fillImageUrl).toBeUndefined();
	});

	it('keeps the stretch offsets of a stretched picture', () => {
		expect(choose(shape({ fillRectLeft: 0.1 }))).toMatchObject({
			imageData: NEW_PICTURE,
			fillRectLeft: 0.1,
		});
	});

	it('drops what describes only the old bitmap', () => {
		const patch = choose(
			shape({
				originalPicturePath: 'ppt/media/hdphoto1.wdp',
				imageEffects: {
					artisticEffect: 'artisticBlur',
					artisticPrerenderedEffect: 'artisticBlur',
					originalImageRelId: 'rId9',
					backgroundRemoval: { top: 0, bottom: 1, left: 0, right: 1 },
				},
			}),
		) as { imageEffects?: object; originalPicturePath?: string };
		expect(patch.imageEffects).toEqual({ artisticEffect: 'artisticBlur' });
		expect(patch.originalPicturePath).toBeUndefined();
	});

	it('keeps the loaded picture when an address is typed', () => {
		const element = shape({ imageData: 'data:image/png;base64,OLD=' });
		const patch = formatEditPatch(element, {
			shapeStyle: { fillMode: 'image', fillImageUrl: 'https://example.com/a.png' },
		});
		expect(patch).not.toHaveProperty('imageData');
	});
});
