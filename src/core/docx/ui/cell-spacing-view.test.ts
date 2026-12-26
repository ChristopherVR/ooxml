import { describe, expect, it } from 'vitest';
import { eighthPoints, twips, type Table, type TableBorderSide } from '../index';
import {
	cellSpacingAttribute,
	cellSpacingView,
	readCellSpacingView,
	writtenCellSpacing,
} from './cell-spacing-view';
import { tableCellViews, tableViewAttrs } from './table-cell-views';
import { tableGridColumns, tableStyle } from './table-render';

const line = (color: string): TableBorderSide => ({
	style: 'single',
	sizeEighthPoints: eighthPoints(8),
	color,
});
const table = (spacing?: Record<string, string>): Table => ({
	type: 'table',
	id: 't',
	layout: 'fixed',
	grid: [2360, 2360].map(twips),
	borders: { top: line('FF0000'), bottom: line('0000FF'), insideV: line('00FF00') },
	writtenProperties: {
		shd: { val: 'clear', color: 'auto', fill: 'FFFF99' },
		...(spacing ? { tblCellSpacing: spacing } : {}),
	},
	rows: [
		[
			{ paragraphs: [], shadingFill: 'auto' },
			{ paragraphs: [], shadingFill: 'C0C0C0' },
		],
	],
});
const spaced = table({ w: '120', type: 'dxa' });

describe('cell spacing in the editing view', () => {
	it('keeps the cells apart in a table with its own borders and shading', () => {
		const css = tableStyle(tableViewAttrs(spaced));
		expect(css).toContain('border-collapse:separate;border-spacing:16px');
		expect(css).toContain('background-color:#FFFF99');
		expect(css).toContain('border-top:1px solid #FF0000');
		expect(css).toContain('border-bottom:1px solid #0000FF');
		expect(css).not.toContain('border-left:');
	});

	it('leaves the style text of other tables as it was', () => {
		for (const plain of [table(), table({ w: '120', type: 'nil' })]) {
			const attrs = tableViewAttrs(plain);
			expect(attrs.cellSpacingView).toBeNull();
			expect(tableStyle(attrs)).toMatch(/^border-collapse:collapse;/);
			expect(tableStyle(attrs)).not.toContain('background-color');
		}
	});

	it('gives the columns the width of the boxes, without the space around them', () => {
		const attrs = { ...tableViewAttrs(spaced), grid: JSON.stringify(spaced.grid) };
		expect(tableGridColumns(attrs, 2)).toEqual([2000 / 15, 2000 / 15]);
	});

	it('draws the inside lines on every side of a cell, and white for an automatic fill', () => {
		const [[first, second]] = tableCellViews(spaced) as [ReturnType<typeof tableCellViews>[0]];
		expect(JSON.parse(first!.attrs.borders!)).toMatchObject({
			left: { color: '00FF00' },
			right: { color: '00FF00' },
			top: { style: 'none' },
		});
		expect(first!.attrs.shadingFill).toBe('FFFFFF');
		expect(second!.attrs.shadingFill).toBe('C0C0C0');
	});

	it('reads only a sound attribute', () => {
		const view = cellSpacingView(spaced, [twips(120)])!;
		expect(readCellSpacingView(JSON.stringify(view))).toEqual(view);
		for (const wrong of [null, '', '{', 'null', '{"twips":"x"}', '{"twips":-1}'])
			expect(readCellSpacingView(wrong)).toBeUndefined();
	});
});

describe('the cell spacing attribute of a table node', () => {
	it('says what the table has of its own', () => {
		expect(cellSpacingAttribute({})).toBe('none');
		expect(cellSpacingAttribute(spaced)).toBe(120);
		expect(cellSpacingAttribute(table({ w: '0', type: 'nil' }))).toBe('nil');
	});

	it('changes the written element only when it says something else', () => {
		const written = spaced.writtenProperties!;
		// Null is a node of an editor that does not know the attribute.
		for (const same of [120, null, undefined, 'x', -5])
			expect(writtenCellSpacing(written, same)).toBe(written);
		expect(writtenCellSpacing(written, 60)).toEqual({
			shd: written.shd,
			tblCellSpacing: { w: '60', type: 'dxa' },
		});
		expect(writtenCellSpacing(written, 'nil')!.tblCellSpacing).toEqual({ w: '0', type: 'nil' });
		expect(writtenCellSpacing(written, 'none')).toEqual({ shd: written.shd });
		expect(writtenCellSpacing(undefined, 'none')).toBeUndefined();
		expect(writtenCellSpacing(undefined, 60)).toEqual({ tblCellSpacing: { w: '60', type: 'dxa' } });
	});
});
