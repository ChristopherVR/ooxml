/** Turned and unfilled labels of the built-in layouts, in the drawing and after a save. */
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../PptxHandler';
import type { PptxSmartArtDrawingShape, SmartArtPptxElement } from '../../types';
import { relayoutSmartArt } from '../smartart-relayout';
import { listBuiltinSmartArtLayouts } from './index';
import { textSmartArtData } from './text-layout';

const FRAME = { width: 640, height: 360 };

function draw(title: string, texts: string[]) {
	const { id } = listBuiltinSmartArtLayouts().find((entry) => entry.title === title)!;
	const data = textSmartArtData(
		texts.map((text) => ({ text, level: 0 })),
		id,
		'x',
	)!;
	return { ...data, drawingShapes: relayoutSmartArt(data, FRAME.width, FRAME.height) };
}
const labelled = (shapes: readonly PptxSmartArtDrawingShape[] | undefined) =>
	(shapes ?? []).filter((shape) => shape.text?.trim());

describe('labels of the built-in layouts', () => {
	it('leaves the text boxes of Upward Arrow unfilled', () => {
		const boxes = labelled(draw('Upward Arrow', ['One', 'Two', 'Three']).drawingShapes);
		expect(boxes).toHaveLength(3);
		for (const box of boxes) {
			expect(box.fillNone).toBe(true);
			expect(box.fontColor?.toLowerCase()).not.toBe('#ffffff');
		}
	});

	it('turns the words of Diverging Arrows as Office does, and keeps them through a save', async () => {
		const data = draw('Diverging Arrows', ['One', 'Two', 'Three']);
		const turns = labelled(data.drawingShapes).map((shape) => shape.textFrameRotation ?? 0);
		// Arrows at 0, 120 and 240 degrees: the last two are turned back by 90 and by 270.
		expect(turns.map(Math.round).sort((a, b) => a - b)).toEqual([0, 30, 330]);
		const { handler, createSlide } = await PptxHandler.create({ title: 'Turned' });
		const slide = createSlide('Blank').build();
		slide.elements.push({
			type: 'smartArt',
			id: 'sa',
			name: 'SmartArt',
			x: 0,
			y: 0,
			...FRAME,
			smartArtData: data,
		} as SmartArtPptxElement);
		const bytes = await handler.save([slide]);
		const loaded = await new PptxHandler().load(bytes.slice().buffer as ArrayBuffer);
		const saved = loaded.slides[0]!.elements.find(({ type }) => type === 'smartArt');
		const after = labelled((saved as SmartArtPptxElement).smartArtData?.drawingShapes);
		expect(after.map((shape) => Math.round(shape.textFrameRotation ?? 0))).toEqual(
			turns.map(Math.round),
		);
	});
});
