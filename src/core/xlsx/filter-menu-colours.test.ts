import { describe, expect, it } from 'vitest';
import { putCell } from './cells';
import { filterMenuModel } from './filter-menu';
import { internStyle, styleAt } from './styles';
import { createWorkbook } from './workbook';

function salesFilter() {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	const base = styleAt(workbook, 0);
	const styleId = internStyle(workbook, {
		...base,
		fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: 'FF336699' } },
		font: { ...base.font, color: { rgb: 'FF442288' } },
	});
	putCell(sheet, 1, 0, { value: 'North', styleId });
	putCell(sheet, 2, 0, { value: 'South', styleId });
	putCell(sheet, 3, 0, { value: 'North' });
	const filter = { range: { start: { row: 0, col: 0 }, end: { row: 4, col: 0 } } };
	return { workbook, sheet, filter };
}

describe('AutoFilter colour choices', () => {
	it('lists shared direct colours once while retaining automatic text and no-fill options', () => {
		const { workbook, sheet, filter } = salesFilter();
		expect(filterMenuModel(workbook, sheet, filter, 0)).toEqual({
			kind: 'text',
			values: [
				{ text: 'North', checked: true },
				{ text: 'South', checked: true },
			],
			blanks: { checked: true },
			fills: ['#336699'],
			fonts: ['#000000', '#442288'],
			noFill: true,
			icons: [],
			hasCriteria: false,
		});
	});

	it('retains different per-row conditional colours for the same underlying style', () => {
		const { workbook, sheet, filter } = salesFilter();
		expect(
			filterMenuModel(workbook, sheet, filter, 0, {
				formatAt: (row) => {
					if (row === 1) return { colorScale: '#2266AA' };
					if (row === 2) {
						return {
							style: {
								fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: 'FF445500' } },
								font: { color: { rgb: 'FF883344' } },
							},
						};
					}
					return undefined;
				},
			}),
		).toMatchObject({
			fills: ['#2266AA', '#445500'],
			fonts: ['#000000', '#442288', '#883344'],
			noFill: true,
		});
	});
});
