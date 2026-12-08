import { describe, expect, it } from 'vitest';
import {
	bandShiftAllowed,
	createEditSession,
	createWorkbook,
	getCell,
	loadXlsx,
	parseRange,
	putCell,
	saveXlsx,
} from '../index';

function range(address: string) {
	const result = parseRange(address);
	if (!result) throw new Error(`Invalid test range: ${address}`);
	return result;
}

function workbookWithFilter(minimum?: number) {
	const workbook = createWorkbook({ sheets: ['Filtered', 'Other'] });
	const sheet = workbook.sheets[0];
	if (!sheet) throw new Error('No sheet');
	for (let row = 0; row < 9; row++)
		for (let col = 0; col < 8; col++)
			putCell(sheet, row, col, { value: 100 * (row + 1) + col + 1 });
	const session = createEditSession(workbook, { recalc: false });
	session.setAutoFilter(0, range('B2:D6'));
	if (minimum !== undefined)
		session.setFilterCriteria(0, 2, {
			custom: { conditions: [{ operator: 'greaterThanOrEqual', value: String(minimum) }] },
		});
	return { workbook, sheet, session };
}

describe('Insert cells on a worksheet with active AutoFilter criteria', () => {
	// Excel 16.0.20625 (Range.Insert): filters admitting all, some, and none of the rows
	// all refuse partial-cell inserts, both within and outside of the filter range.
	it.each([
		[303, [], 'E7', 'right'],
		[403, [2], 'C3', 'right'],
		[703, [2, 3, 4, 5], 'E7', 'down'],
		[403, [2], 'A1', 'down'],
	] as const)(
		'refuses when C >= %i, hiding %j, at %s shifted %s without changing the saved workbook',
		async (minimum, hiddenRows, address, direction) => {
			const { workbook } = workbookWithFilter(minimum);
			const reopened = await loadXlsx(await saveXlsx(workbook));
			const sheet = reopened.sheets[0];
			if (!sheet) throw new Error('No sheet');
			const session = createEditSession(reopened, { recalc: false });
			const selection = range(address);
			const before = await saveXlsx(reopened);
			expect([...sheet.rowInfo].filter(([, row]) => row.hidden).map(([index]) => index)).toEqual(
				hiddenRows,
			);
			expect(bandShiftAllowed(sheet, selection, direction)).toBe(false);
			expect(() => session.insertCellsShift(0, selection, direction)).toThrow(/filtered range/i);
			expect(session.canUndo()).toBe(false);
			expect(await saveXlsx(reopened)).toEqual(before);
		},
	);

	it('allows the same insert after clearing the criterion while leaving filter arrows on', () => {
		const { sheet, session } = workbookWithFilter(403);
		const selection = range('E7');
		expect(bandShiftAllowed(sheet, selection, 'right')).toBe(false);
		session.setFilterCriteria(0, 2, undefined);
		expect(sheet.autoFilter?.range).toEqual(range('B2:D6'));
		expect(bandShiftAllowed(sheet, selection, 'right')).toBe(true);
		session.insertCellsShift(0, selection, 'right');
		expect(getCell(sheet, 6, 5)?.value).toBe(705);
	});

	it('keeps deletes, whole row and column inserts, and edits on other sheets available', () => {
		const { workbook, sheet, session } = workbookWithFilter(403);
		const selection = range('E7');
		expect(bandShiftAllowed(sheet, selection, 'left')).toBe(true);
		session.deleteCellsShift(0, selection, 'left');
		expect(getCell(sheet, 6, 4)?.value).toBe(706);
		const row = range('3:3');
		const column = range('C:C');
		expect(bandShiftAllowed(sheet, row, 'down')).toBe(true);
		session.insertCellsShift(0, row, 'down');
		expect(getCell(sheet, 3, 2)?.value).toBe(303);
		expect(bandShiftAllowed(sheet, column, 'right')).toBe(true);
		session.insertCellsShift(0, column, 'right');
		expect(getCell(sheet, 3, 3)?.value).toBe(303);
		const other = workbook.sheets[1];
		if (!other) throw new Error('No other sheet');
		putCell(other, 6, 4, { value: 'unfiltered' });
		expect(bandShiftAllowed(other, selection, 'right')).toBe(true);
		session.insertCellsShift(1, selection, 'right');
		expect(getCell(other, 6, 5)?.value).toBe('unfiltered');
	});
});
