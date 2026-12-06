import { describe, expect, it } from 'vitest';

import { markClippedTiles, STRIP_CLIPPED_ATTRIBUTE } from './gallery-strip-fit';

function box(el: HTMLElement, left: number, width: number): void {
	el.getBoundingClientRect = () => new DOMRect(left, 0, width, 30);
}

function strip(width: number, tiles: number): HTMLElement {
	const el = document.createElement('div');
	box(el, 100, width);
	for (let index = 0; index < tiles; index++) {
		const tile = document.createElement('button');
		tile.className = 'tile';
		box(tile, 100 + index * 40, 40);
		el.append(tile);
	}
	return el;
}

const clipped = (el: HTMLElement) =>
	[...el.children].map((tile) => tile.hasAttribute(STRIP_CLIPPED_ATTRIBUTE));

describe('markClippedTiles', () => {
	it('hides the tiles a capped strip cuts off, and shows them again once it widens', () => {
		const el = strip(100, 4);
		markClippedTiles(el);
		// The third tile ends at 220, past the strip's right edge at 200.
		expect(clipped(el)).toStrictEqual([false, false, true, true]);
		box(el, 100, 400);
		markClippedTiles(el);
		expect(clipped(el)).toStrictEqual([false, false, false, false]);
	});

	it('leaves a strip that is not laid out alone', () => {
		const el = strip(0, 2);
		markClippedTiles(el);
		expect(clipped(el)).toStrictEqual([false, false]);
	});
});
