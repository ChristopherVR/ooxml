import { describe, expect, it } from 'vitest';
import {
	POWERPOINT_SMALL_CAPS_SCALE,
	powerPointSmallCapsRuns,
	powerPointSmallCapsScale,
	smallCapsRuns,
} from './small-caps';

const pieces = (runs: { text: string; small: boolean; from: number; to: number }[]) =>
	runs.map(({ text, small, from, to }) => [text, small, from, to]);

describe('small caps pieces', () => {
	it("splits by Word's rule by default, with source offsets and capitals", () => {
		expect(pieces(smallCapsRuns('Ab cD1 e', 12))).toEqual([
			['A', false, 0, 1],
			['B C', true, 1, 4],
			['D1', false, 4, 6],
			[' E', true, 6, 8],
		]);
	});

	it('reduces only lowercase letters for PowerPoint, spaces, digits and punctuation stay full', () => {
		expect(pieces(powerPointSmallCapsRuns('Ab cD1 e.f', 20))).toEqual([
			['A', false, 0, 1],
			['B', true, 1, 2],
			[' ', false, 2, 3],
			['C', true, 3, 4],
			['D1 ', false, 4, 7],
			['E', true, 7, 8],
			['.', false, 8, 9],
			['F', true, 9, 10],
		]);
	});

	it('draws PowerPoint lowercase pieces at a plain 0.8 of the size, no half-point rounding', () => {
		const px = (pt: number) => (pt * 4) / 3;
		const sizes = (pt: number) =>
			powerPointSmallCapsRuns('Alorem', px(pt)).map((run) => (run.sizePx * 3) / 4);
		// PowerPoint 16's PDF: 11 pt small caps draw at 8.8 pt (8.76 on its 1/600 in grid).
		expect(sizes(11)[0]).toBeCloseTo(11);
		expect(sizes(11)[1]).toBeCloseTo(8.8);
		expect(sizes(12)[1]).toBeCloseTo(9.6);
		expect(sizes(18)[1]).toBeCloseTo(14.4);
		expect(sizes(13)[1]).toBeCloseTo(10.4);
		expect(POWERPOINT_SMALL_CAPS_SCALE).toBe(0.8);
	});

	it('capitalises accented and Greek lowercase letters, and keeps marks with their letter', () => {
		expect(pieces(powerPointSmallCapsRuns('éàÇ αβ', 20))).toEqual([
			['ÉÀ', true, 0, 2],
			['Ç ', false, 2, 4],
			['ΑΒ', true, 4, 6],
		]);
		expect(pieces(powerPointSmallCapsRuns('éx', 20))).toEqual([['ÉX', true, 0, 3]]);
	});

	it('keeps a lowercase letter with no single capital (ß) as itself, in a piece of its own', () => {
		expect(pieces(powerPointSmallCapsRuns('straße', 20))).toEqual([
			['STRA', true, 0, 4],
			['ß', true, 4, 5],
			['E', true, 5, 6],
		]);
		expect(powerPointSmallCapsRuns('ß', 20)[0]!.sizePx).toBeCloseTo(16);
	});

	it('does not reduce a superscript or subscript run', () => {
		expect(powerPointSmallCapsScale(undefined)).toBe(0.8);
		expect(powerPointSmallCapsScale(0)).toBe(0.8);
		expect(powerPointSmallCapsScale(30000)).toBe(1);
		expect(powerPointSmallCapsScale(-25000)).toBe(1);
	});
});
