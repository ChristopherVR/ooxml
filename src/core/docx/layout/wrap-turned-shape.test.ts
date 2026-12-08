import { expect, it } from 'vitest';
import { floatExclusion, lineBoxesFor } from './wrap';

// Word 16 wraps text tightly around a turned shape's outline when its wrap polygon is not edited
// (`wp:wrapTight` or `wp:wrapThrough`, `edited="0"`): checked with a 200 x 100 pt rectangle turned
// 30 and 330 degrees, text on its left side, against Word's PDF line breaks.
const box = { xPx: 400, yPx: 100, widthPx: 200, heightPx: 100 };
const chart = { label: 'Shape', rotation: 30 };

it('wraps tightly around the outline of a turned shape', () => {
	const turned = floatExclusion({ ...box, wrap: 'tight', chart });
	// The turned corners reach from y 56.7 (top left) to 243.3 (bottom right).
	expect(turned.yPx).toBeCloseTo(56.7, 1);
	expect(turned.yPx + turned.heightPx).toBeCloseTo(243.3, 1);
	const boxes = lineBoxesFor([turned], 0, 0, 640);
	// Beside the top left corner, the outline is at x 425; the text keeps 12 px clear of it.
	expect(boxes(60, 20, true).rightInsetPx).toBeCloseTo(640 - 413, 0);
	// Beside the lowest corner, below the unturned box.
	expect(boxes(220, 20, false).rightInsetPx).toBeGreaterThan(0);
	expect(floatExclusion({ ...box, wrap: 'through', chart }).contour).toEqual(turned.contour);
});

it('keeps the box of a square wrap and of an unturned shape', () => {
	for (const float of [
		{ ...box, wrap: 'square', chart },
		{ ...box, wrap: 'tight', chart: { label: 'Shape' } },
	]) {
		const exclusion = floatExclusion(float);
		expect(exclusion.contour).toBeUndefined();
		expect(exclusion).toMatchObject({ xPx: 388, yPx: 100, widthPx: 224, heightPx: 100 });
	}
});
