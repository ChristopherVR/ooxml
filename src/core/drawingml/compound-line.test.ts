import { describe, expect, it } from 'vitest';
import { getCompoundLineOffsets, getCompoundLineWidths } from './compound-line';
// ── getCompoundLineOffsets ──────────────────────────────────────────────────

describe('getCompoundLineOffsets', () => {
	it('returns [0] for single / undefined compound line', () => {
		expect(getCompoundLineOffsets(undefined, 2)).toStrictEqual([0]);
		expect(getCompoundLineOffsets('sng', 2)).toStrictEqual([0]);
		expect(getCompoundLineOffsets('constructor', 2)).toStrictEqual([0]);
	});

	it('returns 2 offsets for dbl, symmetric around centre', () => {
		const offsets = getCompoundLineOffsets('dbl', 4);
		expect(offsets).toHaveLength(2);
		expect(offsets[0]).toBeLessThan(0);
		expect(offsets[1]).toBeGreaterThan(0);
		expect(Math.abs(offsets[0]!)).toBeCloseTo(Math.abs(offsets[1]!));
	});

	it('returns 2 offsets for thickThin and thinThick', () => {
		expect(getCompoundLineOffsets('thickThin', 4)).toHaveLength(2);
		expect(getCompoundLineOffsets('thinThick', 4)).toHaveLength(2);
	});

	it('returns 3 offsets for tri', () => {
		const offsets = getCompoundLineOffsets('tri', 4);
		expect(offsets).toHaveLength(3);
		expect(offsets[1]).toBe(0); // centre line
	});

	it('fills exactly the line width in the measured proportions', () => {
		// PowerPoint 16, 16 px lines: dbl thirds, thickThin 3:1:1, tri 1:1:2:1:1.
		expect(getCompoundLineOffsets('dbl', 15)).toStrictEqual([-5, 5]);
		expect(getCompoundLineWidths('dbl', 15)).toStrictEqual([5, 5]);
		expect(getCompoundLineOffsets('thickThin', 10)).toStrictEqual([-2, 4]);
		expect(getCompoundLineWidths('thickThin', 10)).toStrictEqual([6, 2]);
		expect(getCompoundLineOffsets('thinThick', 10)).toStrictEqual([-4, 2]);
		const tri = getCompoundLineOffsets('tri', 12);
		expect(tri.map((o) => Math.round(o * 1000) / 1000)).toStrictEqual([-5, 0, 5]);
		expect(getCompoundLineWidths('tri', 12).map((w) => Math.round(w))).toStrictEqual([2, 4, 2]);
	});
});

// ── getCompoundLineWidths ────────────────────────────────────────────────────

describe('getCompoundLineWidths', () => {
	it('returns [base] for single / undefined compound line', () => {
		expect(getCompoundLineWidths(undefined, 4)).toStrictEqual([4]);
		expect(getCompoundLineWidths('sng', 4)).toStrictEqual([4]);
	});

	it('returns 2 widths for dbl, each a third of the line (the gap is the other third)', () => {
		const widths = getCompoundLineWidths('dbl', 4);
		expect(widths).toHaveLength(2);
		const sum = widths.reduce((a, b) => a + b, 0);
		expect(sum).toBeCloseTo(8 / 3);
	});

	it('returns 2 widths for thickThin and thinThick, ordered correctly', () => {
		const tt = getCompoundLineWidths('thickThin', 10);
		expect(tt[0]!).toBeGreaterThan(tt[1]!);
		const tn = getCompoundLineWidths('thinThick', 10);
		expect(tn[0]!).toBeLessThan(tn[1]!);
	});

	it('returns 3 widths for tri', () => {
		expect(getCompoundLineWidths('tri', 4)).toHaveLength(3);
	});

	it('enforces minimum base of 1 when strokeWidth is 0', () => {
		const widths = getCompoundLineWidths('sng', 0);
		expect(widths[0]).toBe(1);
	});
});
