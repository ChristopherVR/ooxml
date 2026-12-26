// Arrange on a right-to-left sheet works on the drawings as they show. Measured with Excel 16: of
// two shapes 60 and 160 points from the leading edge of column A, 40 and 70 wide, Align Left puts
// both at the end of the farther one, and a group keeps the horizontal offsets of its members from
// left to right (`a:off` 9986279875 for the farther one, 9987549875 for the nearer).
import { describe, expect, it } from 'vitest';
import {
	anchorToPixelBox,
	createEditSession,
	createGridMetrics,
	createWorkbook,
	loadXlsx,
	pictureAnchorAt,
	saveXlsx,
	type Workbook,
} from '../index';

/** Two shapes 80 and 213 pixels from the leading edge, 53 and 93 wide. */
function book(rightToLeft: boolean) {
	const workbook = createWorkbook();
	workbook.sheets[0]!.view.rightToLeft = rightToLeft;
	const edit = createEditSession(workbook);
	const add = (col: number, x: number, w: number, name: string) => {
		const anchor = pictureAnchorAt({ row: 1, col }, w, 40);
		anchor.from.colOffset = x * 9525;
		edit.addShape(0, anchor, { kind: 'preset', preset: 'rect', name });
	};
	add(1, 16, 53, 'near');
	add(3, 21, 93, 'far');
	return { workbook, edit };
}
const boxes = (workbook: Workbook) => {
	const sheet = workbook.sheets[0]!;
	const metrics = createGridMetrics(sheet, { zoom: 100, rightToLeft: sheet.view.rightToLeft });
	return sheet.drawings.map(({ anchor }) => {
		const { x, w } = anchorToPixelBox(sheet, anchor, metrics);
		return [Math.round(x), Math.round(w)];
	});
};

describe('arranging drawings on a right-to-left sheet', () => {
	it('aligns them to the sides seen', () => {
		const at = (side: 'left' | 'center' | 'right') => {
			const { workbook, edit } = book(true);
			edit.alignDrawings(0, [0, 1], side);
			return boxes(workbook);
		};
		expect(boxes(book(true).workbook)).toEqual([
			[-133, 53],
			[-306, 93],
		]);
		expect(at('left')).toEqual([
			[-306, 53],
			[-306, 93],
		]);
		expect(at('right')).toEqual([
			[-133, 53],
			[-173, 93],
		]);
	});

	it('groups and ungroups them without moving or mirroring any', async () => {
		for (const rightToLeft of [false, true]) {
			const { workbook, edit } = book(rightToLeft);
			const before = boxes(workbook);
			edit.groupDrawings(0, [0, 1], 'Group 1');
			const reopened = await loadXlsx(await saveXlsx(workbook));
			const [group] = reopened.sheets[0]!.drawings;
			const children = (group?.kind === 'unsupported' && group.shape?.children) || [];
			const [near, far] = children.map(({ frame }) => frame.x);
			expect(near! - far!).toBe((rightToLeft ? 173 : -133) * 9525);
			for (const { frame } of children) expect(frame.x).toBeGreaterThanOrEqual(0);
			createEditSession(reopened).ungroupDrawing(0, 0);
			expect(boxes(reopened)).toEqual(before);
		}
	});

	it('keeps an ungrouped drawing from crossing the edge of column A', () => {
		const { workbook, edit } = book(true);
		edit.groupDrawings(0, [0, 1], 'Group 1');
		edit.rotateDrawing(0, 0, 30);
		edit.ungroupDrawing(0, 0);
		for (const [x, w] of boxes(workbook)) expect(x! + w!).toBeLessThanOrEqual(0);
	});
});
