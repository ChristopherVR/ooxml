import { describe, expect, it } from 'vitest';
import { lineBoxesFor, type Exclusion } from './wrap';

describe('lineBoxesFor at the bottom of the page', () => {
	// A picture anchored in the footer that rises 10 px into the body, over the left half.
	const footerPicture: Exclusion = {
		xPx: 0,
		yPx: 990,
		widthPx: 300,
		heightPx: 40,
		topAndBottom: false,
	};
	const track = { topPx: 100, bottomPx: 1000 };
	const boxes = lineBoxesFor([footerPicture], 100, 0, 600, track);

	it('wraps a line that ends above the bottom margin around the picture', () => {
		expect(boxes(876, 20)).toMatchObject({ leftInsetPx: 300, rightInsetPx: 0 });
	});

	it('lays out a line past the bottom margin at the full width it gets on the next page', () => {
		// The line does not fit and moves on: narrowing it here would change how many lines the rest
		// of the paragraph takes, and widow control counts them (Word 16 leaves 2 + 2, not 3 + 1).
		expect(boxes(886, 20)).toEqual({ leftInsetPx: 0, rightInsetPx: 0, gapBeforePx: 0 });
	});
});
