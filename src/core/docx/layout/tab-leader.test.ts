import { describe, expect, it } from 'vitest';
import { leaderCharacter, tabLeaderRun } from './tab-leader';

// A period 3.6 px wide (about 2.7 pt): a grid advance of 22.5 units, rounded to 22.
const measurer = { widthOf: (text: string) => text.length * 3.6 };
const font = { family: 'Calibri', sizePx: 14.6667 };
const UNITS = 600 / 96;

describe('tabLeaderRun (#449)', () => {
	it('puts dots on a grid of their advance anchored at the page edge', () => {
		const run = tabLeaderRun(measurer, 'dot', 300, font, 94.45, 40)!;
		const advanceUnits = run.advancePx * UNITS;
		expect(Number.isInteger(Math.round(advanceUnits * 1e6) / 1e6)).toBe(true);
		// The first dot's cell starts on a whole multiple of the advance from the page's left edge.
		const firstUnits = (94.45 + run.xPx) * UNITS;
		expect(firstUnits / advanceUnits).toBeCloseTo(Math.round(firstUnits / advanceUnits), 6);
		// It is not before the end of the text before the tab.
		expect(run.xPx).toBeGreaterThanOrEqual(40 - 1e-6);
		// And the dots stay within the tab.
		expect(run.xPx + run.widthPx).toBeLessThanOrEqual(340 + 1e-6);
		expect(run.text).toBe('.'.repeat(run.text.length));
		expect(run.widthPx).toBeCloseTo(run.text.length * run.advancePx, 6);
	});

	it('leaves a gap before the first dot when the text ends inside a cell', () => {
		const run = tabLeaderRun(measurer, 'dot', 300, font, 94.45, 40.3)!;
		expect(run.xPx).toBeGreaterThan(40.3 - 1e-9);
		expect(run.xPx - 40.3).toBeLessThan(run.advancePx + 1e-6);
	});

	it('starts on the shared grid after text placed by an earlier plain tab', () => {
		const previousStop = 236.25 / UNITS;
		const textEnd = 253.55 / UNITS;
		const run = tabLeaderRun(measurer, 'dot', 300, font, 0, textEnd, previousStop)!;
		expect(run.xPx * UNITS).toBeCloseTo(253, 6);
	});

	it('has no characters for a rule leader', () => {
		expect(tabLeaderRun(measurer, 'heavy', 300, font, 0, 0)).toBeUndefined();
		expect(leaderCharacter('heavy')).toBeUndefined();
		expect(leaderCharacter('hyphen')).toBe('-');
	});

	// Word 16 writes an underscore leader as characters on the same grid as dots: in Calibri
	// Italic 9.96 pt, 63 underscores 4.92 pt apart (41 units), the first at 226.37 pt (46 cells).
	it('puts underscores on the grid of their advance', () => {
		const run = tabLeaderRun(measurer, 'underscore', 300, font, 94.45, 40)!;
		expect(run.text).toBe('_'.repeat(run.text.length));
		expect(run.text.length).toBeGreaterThan(0);
		expect(run).toEqual({
			...tabLeaderRun(measurer, 'dot', 300, font, 94.45, 40)!,
			text: run.text,
		});
	});
});
