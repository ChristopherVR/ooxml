import { describe, expect, it } from 'vitest';
import {
	cssBorderSide,
	paragraphBoxCss,
	tableCellStyle,
	tableGridColumns,
	tableStyle,
} from './table-render';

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

	it('goes back to the grid of the table once a column edit leaves the layout grid behind', () => {
		const layoutGrid = JSON.stringify([1800, 1800]);
		expect(tableGridColumns({ grid: JSON.stringify([1800, 1800, 1800]), layoutGrid }, 3)).toEqual([
			120, 120, 120,
		]);
		expect(tableGridColumns({ grid: null, layoutGrid }, 3)).toBeNull();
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

describe('style text from attributes that a co-author wrote', () => {
	const color = '#000000;margin:9px';

	it('draws a line from its checked colour, size and style only', () => {
		expect(cssBorderSide({ style: 'dashed', sizeEighthPoints: 12, color: '#4472C4' })).toBe(
			'2px dashed #4472C4',
		);
		expect(cssBorderSide({ style: 'single', color: 'auto' })).toBe('1px solid #000000');
		const bad = { style: ['double'], sizeEighthPoints: '8px', color } as never;
		expect(cssBorderSide(bad)).toBe('1px none #000000');
	});

	it('leaves out a cell fill that is no colour', () => {
		expect(tableCellStyle({ shadingFill: '#D9E2F3' })).toContain('background-color:#D9E2F3');
		expect(tableCellStyle({ shadingFill: color })).not.toContain('margin');
		const borders = JSON.stringify({ right: { style: 'single', color, shadow: true } });
		expect(tableCellStyle({ borders })).not.toContain('margin');
		expect(tableStyle({ borders: JSON.stringify({ top: { style: 'single', color } }) })).toContain(
			'--dve-cell-border:1px solid #000000',
		);
	});

	it('reads margins and paragraph spaces as numbers', () => {
		expect(tableCellStyle({ margins: 'null' })).toContain('padding:var(--dve-cell-padding-top');
		expect(tableCellStyle({ margins: '{"left":"5px"}' })).toContain('var(--dve-cell-padding-left');
		const top = { style: 'single', spacePoints: '1px;margin:9px' };
		const group = { joinPrevious: false, joinNext: false, insideBelowPx: '9px' as never };
		const css = paragraphBoxCss(JSON.stringify({ top }), color, undefined, group).join(';');
		expect(css).toContain('padding-top:0px;padding-bottom:0px');
		expect(css).not.toContain('margin');
	});
});
