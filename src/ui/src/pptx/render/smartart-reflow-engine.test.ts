import {
	relayoutSmartArt,
	type PptxSmartArtData,
	type PptxSmartArtDrawingShape,
} from 'ooxml-core/pptx';
import { listTextSmartArtLayouts, textSmartArtData } from 'ooxml-core/pptx/smartart-layouts';
import { describe, expect, it } from 'vitest';

import { rebuildDrawingShapesIfCleared } from './smartart-reflow-to-shapes';

const ITEMS = ['Discover', 'Design', 'Build', 'Launch'];
const BOX = { width: 640, height: 360 };

function diagram(title: string): PptxSmartArtData {
	const { id } = listTextSmartArtLayouts().find((entry) => entry.title === title)!;
	return {
		...textSmartArtData(
			ITEMS.map((text) => ({ text, level: 0 })),
			id,
			'x',
		)!,
		drawingShapes: [],
	};
}
const place = ({ x, y, width, height, shapeType, text }: PptxSmartArtDrawingShape) => ({
	x,
	y,
	width,
	height,
	shapeType,
	text,
});

describe('rebuilding a diagram that has a layout definition', () => {
	it.each(['Basic Chevron Process', 'Alternating Flow', 'Basic Timeline'])(
		'draws every item of %s, as the saved file does',
		(title) => {
			const data = diagram(title);
			const palette = ['#4472C4', '#ED7D31'];
			const shapes = rebuildDrawingShapesIfCleared(
				data,
				undefined,
				palette,
				'flat',
				'x',
				BOX,
			).drawingShapes!;
			const words = shapes.flatMap(({ text }) => text?.split('\n') ?? []);
			expect(words.filter((word) => ITEMS.includes(word)).sort()).toEqual([...ITEMS].sort());
			expect(shapes.map(place)).toEqual(relayoutSmartArt(data, BOX.width, BOX.height).map(place));
		},
	);
});
