import { describe, expect, it } from 'vitest';
import type { ConditionalFormat } from '../model';
import { createWorkbook } from '../workbook';
import { ConditionalStatsCache } from './cf-stats-cache';
import { computeStats } from './cf-values';

const col = (c: number) => ({ start: { row: 0, col: c }, end: { row: 9, col: c } });
const format = (c: number): ConditionalFormat => ({ ranges: [col(c)], rules: [] });

describe('ConditionalStatsCache', () => {
	function setup() {
		const wb = createWorkbook();
		const sheet = wb.sheets[0]!;
		const formats = [format(0), format(1)];
		sheet.conditionalFormats.push(...formats);
		const cache = new ConditionalStatsCache();
		const computed: number[] = [];
		const ask = () =>
			formats.map((f, i) =>
				cache.stats(sheet, f, () => {
					computed.push(i);
					return computeStats([i]);
				}),
			);
		return { wb, sheet, formats, cache, computed, ask };
	}

	it('recomputes only the formats a changed area meets', () => {
		const { sheet, cache, computed, ask } = setup();
		cache.forget(sheet, 0, undefined);
		ask();
		expect(computed).toEqual([0, 1]);
		cache.forget(sheet, 0, [
			{ sheet: 0, range: { start: { row: 3, col: 1 }, end: { row: 3, col: 4 } } },
		]);
		ask();
		expect(computed).toEqual([0, 1, 1]);
		cache.forget(sheet, 0, [{ sheet: 1, range: col(0) }]);
		cache.forget(sheet, 0, []);
		ask();
		expect(computed).toEqual([0, 1, 1]);
	});

	it('starts over when anything changed or the sheet differs', () => {
		const { wb, sheet, cache, computed, ask } = setup();
		cache.forget(sheet, 0, undefined);
		ask();
		cache.forget(sheet, 0, undefined);
		ask();
		expect(computed).toEqual([0, 1, 0, 1]);
		cache.forget(sheet, 1, []);
		ask();
		expect(computed).toHaveLength(6);
		ask();
		expect(computed).toHaveLength(6);
		// Statistics asked for a sheet other than the one last forgotten for are never kept.
		const other = createWorkbook().sheets[0]!;
		cache.forget(other, 0, []);
		ask();
		ask();
		expect(computed).toHaveLength(10);
		expect(wb.sheets[0]).toBe(sheet);
	});

	it('recomputes a format whose ranges changed in place, and drops removed formats', () => {
		const { sheet, formats, cache, computed, ask } = setup();
		cache.forget(sheet, 0, undefined);
		ask();
		formats[0]!.ranges = [col(5)];
		ask();
		expect(computed).toEqual([0, 1, 0]);
		sheet.conditionalFormats.splice(1, 1);
		cache.forget(sheet, 0, []);
		cache.stats(sheet, formats[1]!, () => {
			computed.push(9);
			return computeStats([]);
		});
		expect(computed).toEqual([0, 1, 0, 9]);
	});
});
