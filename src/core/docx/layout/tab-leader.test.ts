import { describe, expect, it } from 'vitest';
import { tabLeaderRun } from './tab-leader';

// A glyph 3.6 px wide (about 2.7 pt): a grid advance of 22.5 units, rounded to 23.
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

	it.each(['underscore', 'heavy'])('puts %s leaders on the underscore grid', (style) => {
		const run = tabLeaderRun(measurer, style, 300, font, 94.45, 40.3)!;
		expect(run.text).toBe('_'.repeat(run.text.length));
		expect((94.45 + run.xPx) / run.advancePx).toBeCloseTo(37, 6);
		expect(run.xPx).toBeGreaterThanOrEqual(40.3);
		expect(run.xPx + run.widthPx).toBeLessThanOrEqual(340.3);
	});
});
