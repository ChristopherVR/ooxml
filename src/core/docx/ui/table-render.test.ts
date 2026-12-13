import { describe, expect, it } from 'vitest';
import { tableCellStyle, tableGridColumns, tableStyle } from './table-render';

describe('tableGridColumns', () => {
	it('gives the grid widths in pixels when there is one per column (#322)', () => {
		expect(tableGridColumns({ grid: JSON.stringify([2340, 2100, 2100, 2100]) }, 4)).toEqual([
			156, 140, 140, 140,
		]);
	});

	it("draws a fixed table's columns from the grid Word rebuilds from the cells (s25)", () => {
		const attrs = { grid: JSON.stringify([3120, 3120]), layoutGrid: JSON.stringify([1800, 1800]) };
		expect(tableGridColumns(attrs, 2)).toEqual([120, 120]);
	});

	it('ignores a missing, malformed or mismatched grid', () => {
		expect(tableGridColumns({}, 2)).toBeNull();
		expect(tableGridColumns({ grid: '[1440' }, 1)).toBeNull();
		expect(tableGridColumns({ grid: JSON.stringify([1440, 1440]) }, 3)).toBeNull();
		expect(tableGridColumns({ grid: JSON.stringify([1440, 0]) }, 2)).toBeNull();
	});
});

describe('tableCellStyle', () => {
	it("lets a narrow preferred width undercut Draft's 44px minimum (#713)", () => {
		expect(tableCellStyle({ widthTwips: 400 })).toContain(
			'min-width:min(44px, 26.666666666666668px)',
		);
		expect(tableCellStyle({ widthTwips: null })).not.toContain('min-width');
	});

	it("draws the table style's vertical alignment and margins under the cell's own", () => {
		const styled = { styleVerticalAlign: 'center', styleMargins: JSON.stringify({ left: 720 }) };
		expect(tableCellStyle(styled)).toContain('vertical-align:middle');
		expect(tableCellStyle(styled)).toMatch(/padding:[^;]* 48px$|padding:[^;]* 48px;/);
		const own = { ...styled, verticalAlign: 'bottom', margins: JSON.stringify({ left: 360 }) };
		expect(tableCellStyle(own)).toContain('vertical-align:bottom');
		expect(tableCellStyle(own)).toMatch(/padding:[^;]* 24px(;|$)/);
	});
});

describe('tableStyle', () => {
	it('ignores the stored indent when the table is right aligned, retaining it for left alignment', () => {
		expect(tableStyle({ alignment: 'right', indentTwips: 600 })).toMatch(/margin-left:auto(?:;|$)/);
		expect(tableStyle({ alignment: 'right', indentTwips: 600 })).not.toContain('margin-left:40px');
		expect(tableStyle({ alignment: 'left', indentTwips: 600 })).toContain('margin-left:40px');
	});
	it('aligns and indents a table from its style when it sets neither', () => {
		expect(tableStyle({ styleAlignment: 'center' })).toContain(
			'margin-left:auto;margin-right:auto',
		);
		expect(tableStyle({ styleIndentTwips: 720 })).toContain('margin-left:48px');
		expect(tableStyle({ alignment: 'left', styleAlignment: 'center' })).not.toContain('auto');
	});
});
