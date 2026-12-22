import { describe, expect, it } from 'vitest';

import type { PptxChartData, PptxChartSeries } from '../../types';
import {
	beginChartSave,
	chartSeriesIds,
	endChartSave,
	partSeriesOrder,
	partStructureEdits,
} from './chart-live-order';

const LISTING = { live: [0, 1, 2], part: [0, 2, 1] };
const series = (...ids: (number | undefined)[]): PptxChartSeries[] =>
	ids.map((idx) => ({ name: `S${idx ?? '?'}`, values: [], ...(idx === undefined ? {} : { idx }) }));
const chart = (...ids: (number | undefined)[]): PptxChartData => ({
	chartType: 'bar',
	categories: [],
	series: series(...ids),
});
const names = (data: PptxChartData) => data.series.map(({ name }) => name);

describe('the order of a chart part whose data keeps its own', () => {
	it('is found by index, with new series last and a restored one at its plot order', () => {
		expect(partSeriesOrder(series(0, 1, 2), LISTING)).toEqual([0, 2, 1]);
		expect(partSeriesOrder(series(1, 2), LISTING)).toEqual([1, 0]);
		expect(partSeriesOrder(series(0, 1, 2, undefined), LISTING)).toEqual([0, 2, 1, 3]);
		expect(partSeriesOrder(series(0, 1, 2, 3), { live: [0, 2, 3], part: [0, 3, 2] })).toEqual([
			0, 1, 3, 2,
		]);
	});

	it('is not known once series were moved or share an index', () => {
		expect(partSeriesOrder(series(1, 0, 2), LISTING)).toBeUndefined();
		expect(partSeriesOrder(series(0, 1, 1), LISTING)).toBeUndefined();
		expect(chartSeriesIds(series(0, undefined))).toBeUndefined();
	});

	it('translates the positions of recorded series edits one by one', () => {
		expect(
			partStructureEdits(
				[
					{ kind: 'remove-series', series: 1 },
					{ kind: 'add-series' },
					{ kind: 'remove-series', series: 1 },
					{ kind: 'remove-series', series: 1 },
				],
				LISTING,
			),
		).toEqual([
			{ kind: 'remove-series', series: 2 },
			{ kind: 'add-series' },
			{ kind: 'remove-series', series: 1 },
			{ kind: 'remove-series', series: 1 },
		]);
		expect(partStructureEdits([{ kind: 'remove-series', series: 9 }], LISTING)).toBeUndefined();
	});
});

describe('a chart save beside its live data', () => {
	it('works on the data itself without a listing outside a session', () => {
		const live = chart(0, 1, 2);
		const save = beginChartSave(live, undefined, false);
		expect(save.work).toBe(live);
		expect(endChartSave(save, true, false)).toBeUndefined();
	});

	it('gives a shared session its order back and returns both orders', () => {
		const live = chart(0, 1, 2);
		live.style = { legendEntries: [{ index: 1, deleted: true }] };
		const save = beginChartSave(live, undefined, true);
		expect(save.work).not.toBe(live);
		save.work.series = series(0, 2, 1);
		save.work.style = { legendEntries: [{ index: 2, deleted: true }] };
		expect(names(live)).toEqual(['S0', 'S1', 'S2']);
		expect(endChartSave(save, true, true)).toEqual(LISTING);
		expect(names(live)).toEqual(['S0', 'S1', 'S2']);
		expect(live.style.legendEntries).toEqual([{ index: 1, deleted: true }]);
	});

	it('takes the order of the part in the first save after the session', () => {
		const live = chart(0, 1, 2);
		const save = beginChartSave(live, LISTING, false);
		expect(names(save.work)).toEqual(['S0', 'S2', 'S1']);
		expect(endChartSave(save, true, false)).toBeUndefined();
		expect(names(live)).toEqual(['S0', 'S2', 'S1']);
	});

	it('writes nothing to data the save did not change', () => {
		const live = Object.freeze(chart(0, 1, 2));
		expect(endChartSave(beginChartSave(live, LISTING, true), false, true)).toBeUndefined();
		expect(names(live)).toEqual(['S0', 'S1', 'S2']);
	});

	it('places a new series by the index the save gave it', () => {
		const live = chart(0, 1, 2, undefined);
		const save = beginChartSave(live, undefined, true);
		save.work.series = series(0, 3, 1, 2);
		expect(endChartSave(save, true, true)).toEqual({ live: [0, 1, 2, 3], part: [0, 3, 1, 2] });
	});
});
