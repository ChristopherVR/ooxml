import { expect, it } from 'vitest';
import { formatRange, parseRange, rangeSize } from '../../xlsx/address';
import type { RowInfo, ColumnInfo } from '../../xlsx/model';
import { specialCells } from './excel-special-cells';
import type { VbaWorksheetPort } from './office-excel';

function layout() {
	const rows = new Map<number, RowInfo>();
	const columns: ColumnInfo[] = [];
	const view = { rowInfo: rows, columns, hiddenByDefault: false };
	const unexpected = (): never => {
		throw new Error('Visibility must not examine cell values or the used range');
	};
	const sheet: VbaWorksheetPort = {
		name: 'Data',
		visibility: () => view,
		read: unexpected,
		write: unexpected,
		formula: unexpected,
		usedRange: unexpected,
	};
	const visible = (...areas: string[]) =>
		specialCells(
			sheet,
			areas.map((a) => parseRange(a)!),
			[{ t: 'long', v: 12 }],
		);
	const addresses = (...areas: string[]) => visible(...areas).map(formatRange);
	return { rows, columns, view, sheet, visible, addresses };
}

// Desktop Excel 16.0.20625, blank workbook. Set B2:E5 to 7, hide
// row 3 and column D. The visibility filter ignores the used bounds.
it('keeps visible rectangles in row-major order, including empty cells outside used data', () => {
	const { rows, columns, addresses, visible } = layout();
	rows.set(2, { hidden: true });
	columns.push({ min: 3, max: 3, hidden: true });
	expect(addresses('B2:E5')).toEqual(['B2:C2', 'E2', 'B4:C5', 'E4:E5']);
	expect(addresses('A1:F6')).toEqual(['A1:C2', 'E1:F2', 'A4:C6', 'E4:F6']);
	expect(addresses('A1:B2', 'D3:E4')).toEqual(['A1:B2', 'E4']);
	expect(addresses('F6:H8')).toEqual(['F6:H8']);
	expect(visible('B2:E5').reduce((n, a) => n + rangeSize(a), 0)).toBe(9);
	expect(() => visible('D3:D4')).toThrow(/No cells/);
});

it('keeps a single cell until a hidden row or column causes Excel to use the full grid', () => {
	const { rows, columns, addresses, visible } = layout();
	rows.set(2, { height: 28 });
	expect(addresses('F1')).toEqual(['F1']);
	columns.push({ min: 3, max: 3, hidden: true });
	expect(visible('F1').map(rangeSize)).toEqual([3 * 1048576, 16380 * 1048576]);
	rows.set(2, { hidden: true });
	expect(visible('D3').reduce((n, a) => n + rangeSize(a), 0)).toBe(17178804225);
	rows.clear();
	columns.push({ min: 3, max: 3, hidden: false });
	expect(addresses('B2')).toEqual(['B2']);
	rows.set(10000, { hidden: true });
	expect(visible('B2').map((a) => [a.start.row, a.end.row])).toEqual([
		[0, 9999],
		[10001, 1048575],
	]);
});

it('observes filters, zero sizes, overlapping definitions and rows hidden by default', () => {
	const { rows, columns, addresses, view } = layout();
	rows.set(1, { filteredOut: true });
	rows.set(2, { height: 0 });
	columns.push({ min: 0, max: 3, width: 0 }, { min: 1, max: 2, width: 9 });
	expect(addresses('A1:D5')).toEqual(['B1:C1', 'B4:C5']);
	view.hiddenByDefault = true;
	rows.set(3, { height: 12 });
	rows.set(4, { hidden: false });
	expect(addresses('A1:D6')).toEqual(['B4:C5']);
});

it('rejects excessive fragmentation, unbounded layout work and a missing visibility port', () => {
	const { rows, columns, visible, sheet } = layout();
	for (let i = 1; i < 514; i += 2) rows.set(i, { hidden: true });
	expect(() => visible('A1:B515')).toThrow();
	expect(visible('A1:B6')).toHaveLength(3);
	for (let i = 0; i < 7; i++) columns.push({ min: 0, max: 16383 });
	expect(() => visible('A1:B3')).toThrow();
	delete sheet.visibility;
	expect(() => visible('A1:B3')).toThrow();
});
