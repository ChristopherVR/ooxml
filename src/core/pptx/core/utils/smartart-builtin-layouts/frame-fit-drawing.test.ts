/** No built-in layout draws past its frame, however it was laid out again. */
import { describe, expect, it } from 'vitest';

import { turnedBounds } from '../../../../geometry/turned-rect';
import type { PptxSmartArtDrawingShape } from '../../types';
import { addSmartArtNode } from '../smartart-editing';
import { regenerateSmartArtDrawingShapes, relayoutSmartArt } from '../smartart-relayout';
import { listBuiltinSmartArtLayouts } from './index';
import { textSmartArtData } from './text-layout';

const PARAGRAPHS = ['Discover', 'Design', 'Build', 'Launch'].map((text) => ({ text, level: 0 }));
const FRAMES = [
	{ width: 267, height: 53 },
	{ width: 130, height: 400 },
	{ width: 640, height: 360 },
];

function outside(shapes: PptxSmartArtDrawingShape[], width: number, height: number): boolean {
	return shapes.some((shape) => {
		const box = turnedBounds(shape, shape.rotation);
		return (
			box.x < -3 || box.y < -3 || box.x + box.width > width + 3 || box.y + box.height > height + 3
		);
	});
}

describe('a diagram laid out again', () => {
	it.each(FRAMES)(
		'stays inside a $width x $height frame after a layout pick, an edit and a save',
		({ width, height }) => {
			const spilled = listBuiltinSmartArtLayouts().flatMap(({ id, title }) => {
				const data = textSmartArtData(PARAGRAPHS, id, 'x')!;
				const edited = addSmartArtNode(data, 'Measure');
				const drawings = [
					relayoutSmartArt(data, width, height),
					relayoutSmartArt(edited, width, height),
					regenerateSmartArtDrawingShapes(edited, width, height),
				];
				return drawings.some((shapes) => outside(shapes, width, height)) ? [title] : [];
			});
			expect(spilled).toEqual([]);
		},
		120_000,
	);
});
