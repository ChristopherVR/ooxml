/**
 * The grid every slide of an outline deck sits on, and its text sizes. Lengths are pixels on a
 * 1280 x 720 slide, sizes are points.
 *
 * @module outline/deck-grid
 */
import type { DeckDesign, Frame } from './deck-design-types';

/** The grid: 80 px side margins, everything under the title between 168 and 632 px. */
export const GRID = { left: 80, top: 168, width: 1120, height: 464, gap: 32 } as const;
export const TITLE: Frame = { x: GRID.left, y: 48, width: GRID.width, height: 96 };
export const BODY: Frame = { x: GRID.left, y: GRID.top, width: GRID.width, height: GRID.height };

/** Text sizes in points. A slide steps down from them only when its text needs the room. */
export const SIZE = {
	cover: 48,
	section: 44,
	detail: 22,
	byline: 16,
	body: 24,
	heading: 22,
	column: 20,
	takeaway: 20,
	quote: 34,
	source: 18,
	figure: { 1: 138, 2: 88, 3: 66, 4: 54 } as Readonly<Record<number, number>>,
	caption: 20,
	note: 16,
} as const;

/** Space before each point of a list, points. */
export const BEFORE = 14;

const PAD = 32;
export const half = (GRID.width - GRID.gap) / 2;

/** Frames of the two comparison columns, or of the visual and the takeaways beside it. */
export function splitFrames(design: DeckDesign) {
	const card = design.panel === 'card';
	// A card has room on all sides. A rule stands at the left edge, away from the text.
	const inner = (x: number, width: number) => {
		const left = card || x > GRID.left ? PAD : 0;
		return { x: x + left, width: width - left - (card ? PAD : 0) };
	};
	const columns = [inner(GRID.left, half), inner(GRID.left + half + GRID.gap, half)] as const;
	const top = GRID.top + (card ? 24 : 0);
	const bottom = GRID.top + GRID.height - (card ? 24 : 0);
	const aside = inner(840, 360);
	return {
		headings: columns.map((c) => ({ ...c, y: top, height: 56 })),
		columns: columns.map((c) => ({ ...c, y: top + 76, height: bottom - top - 76 })),
		visual: { x: GRID.left, y: GRID.top, width: 728, height: GRID.height },
		aside: { ...aside, y: top, height: bottom - top },
	};
}

/** Frames of 1 to 4 key figures and the captions under them. */
export function figureFrames(count: number) {
	const width = (GRID.width - GRID.gap * 2 * (count - 1)) / count;
	const top = count === 1 ? 184 : 224;
	const height = count === 1 ? 208 : 136;
	return Array.from({ length: count }, (_, i) => {
		const x = GRID.left + i * (width + GRID.gap * 2);
		return {
			value: { x, y: top, width, height },
			caption: { x, y: top + height + 24, width: count === 1 ? 880 : width, height: 248 },
		};
	});
}

export const QUOTE = {
	text: { x: 208, y: 200, width: 912, height: 288 },
	source: { x: 208, y: 512, width: 912, height: 72 },
} as const;
