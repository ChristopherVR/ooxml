import { describe, expect, it } from 'vitest';
import { PageCursor } from './page-cursor';
import type { LayoutParagraphBox } from './result';

const geometry = {
	widthPx: 600,
	heightPx: 800,
	marginTopPx: 50,
	marginRightPx: 50,
	marginBottomPx: 50,
	marginLeftPx: 50,
};
const box = (): LayoutParagraphBox => ({
	kind: 'paragraph',
	blockId: 'p',
	yPx: 0,
	heightPx: 20,
	lines: [],
});

describe('columns on which nothing stays', () => {
	it('ends a run of them, and starts again once content stays', () => {
		const cursor = new PageCursor([], geometry, { count: 2, gapPx: 10 });
		expect(cursor.followsEmptyColumn).toBe(false);
		let moves = 0;
		while (!cursor.mustPlace) {
			cursor.newColumn();
			expect(++moves).toBeLessThan(20);
		}
		expect(moves).toBe(8);
		cursor.place(box(), 20);
		cursor.newColumn();
		expect([cursor.mustPlace, cursor.followsEmptyColumn]).toEqual([false, false]);
	});

	it('does not count a part that shows nothing of its source', () => {
		const cursor = new PageCursor([], geometry, { count: 1, gapPx: 0 });
		for (let page = 0; page < 9; page++) {
			cursor.place(box(), 20, 0, false);
			cursor.newColumn();
		}
		expect(cursor.mustPlace).toBe(true);
	});
});
