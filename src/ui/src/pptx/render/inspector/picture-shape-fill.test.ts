import type { PptxElement } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { formatEditPatch, planFormatFanOut } from './format-fan-out';
import { isPictureFilledShape, shapeFillStyleOf } from './picture-shape-fill';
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
});
