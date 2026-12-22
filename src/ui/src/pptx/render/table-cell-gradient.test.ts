import type { PptxTableCellStyle } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { tableCellGradientCss, tableCellGradientPatch } from './table-cell-gradient';

const style: PptxTableCellStyle = {
	fillMode: 'gradient',
	gradientFillType: 'linear',
	gradientFillAngle: 90,
	gradientFillCss: 'old',
	gradientFillStops: [
		{ color: '#4472c4', position: 0, colorRef: { scheme: 'accent1' } },
		{ color: '#ffffff', position: 100, colorRef: { scheme: 'bg1' } },
	],
};

describe('tableCellGradientPatch', () => {
	it('paints the gradient as edited', () => {
		const turned = tableCellGradientPatch(style, { gradientFillAngle: 0 });
		expect(turned.gradientFillCss).toMatch(/^linear-gradient\(90deg/u);
		const radial = tableCellGradientPatch(style, { gradientFillType: 'radial' });
		expect(radial.gradientFillCss).toMatch(/^radial-gradient/u);
	});

	it('unlinks only the stop with another colour from the theme', () => {
		const [first, last] = style.gradientFillStops!;
		const patch = tableCellGradientPatch(style, {
			gradientFillStops: [{ ...first!, color: '#ff0000' }, last!],
		});
		expect(patch.gradientFillStops?.map((stop) => stop.colorRef)).toEqual([
			undefined,
			{ scheme: 'bg1' },
		]);
	});

	it('takes a colour in other letters for the same one', () => {
		const patch = tableCellGradientPatch(style, {
			gradientFillStops: style.gradientFillStops!.map((stop) => ({
				...stop,
				color: stop.color.toUpperCase(),
			})),
		});
		expect(patch.gradientFillStops?.[0]?.colorRef).toEqual({ scheme: 'accent1' });
	});

	it('drops the gradient when the cell gets another fill, and leaves other edits alone', () => {
		const pattern = tableCellGradientPatch(style, { fillMode: 'pattern' });
		expect(pattern).toEqual({ fillMode: 'pattern' });
		expect('gradientFillCss' in pattern).toBe(true);
		expect(tableCellGradientPatch(style, { bold: true })).toStrictEqual({ bold: true });
	});
});

describe('tableCellGradientCss', () => {
	it('is built from the stops, and only for a gradient fill', () => {
		expect(tableCellGradientCss(style)).toMatch(/^linear-gradient/u);
		expect(tableCellGradientCss({ ...style, fillMode: 'solid' })).toBeUndefined();
		expect(tableCellGradientCss({ fillMode: 'gradient' })).toBeUndefined();
	});
});
