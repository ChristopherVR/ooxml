/** The measure of the built-in layouts must itself see a label that left the diagram. */
import { describe, expect, it } from 'vitest';

import type { PptxSmartArtDrawingShape } from '../../types';
import { diagramFaults } from './text-layout-check';

const FRAME = { width: 640, height: 360 };

function faults(label: Partial<PptxSmartArtDrawingShape>): string[] {
	const shape = {
		id: 's1',
		shapeType: 'rect',
		x: 100,
		y: 100,
		width: 200,
		height: 100,
		text: 'One',
		fontSize: 16,
		...label,
	};
	return diagramFaults([shape], ['One'], FRAME);
}
const textFrame = (x: number, y: number, width: number, height: number, turn?: number) => ({
	textFrameX: x,
	textFrameY: y,
	textFrameWidth: width,
	textFrameHeight: height,
	...(turn && { textFrameRotation: turn }),
});

describe('the place of a label in the check of a diagram', () => {
	it('finds nothing wrong with a label inside the diagram, turned or not', () => {
		expect(faults({})).toEqual([]);
		expect(faults(textFrame(110, 110, 180, 80))).toEqual([]);
		// Unturned it would reach past the left edge; turned it stands inside.
		expect(faults(textFrame(-80, 160, 200, 40, 270))).toEqual([]);
	});

	it('reports a text box outside the diagram although its shape is inside', () => {
		const outside = ['words outside the frame: One'];
		expect(faults(textFrame(600, 110, 180, 80))).toEqual(outside);
		expect(faults(textFrame(110, -60, 180, 80))).toEqual(outside);
		// Inside as it is written down, above the top edge once turned.
		expect(faults(textFrame(200, 10, 200, 40, 90))).toEqual(outside);
	});
});
