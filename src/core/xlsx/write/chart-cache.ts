import { MAX_COL, MAX_ROW, rangeSize } from '../address';
import { getValue } from '../cells';
import { categoryValue } from '../chart-label';
import { resolveSparklineRange } from '../layout/sparkline-data';
import type { CellValue, ChartObject, Workbook, Worksheet } from '../model';
import { chartSpaceWithSeries } from '../edit/chart-space-series';
import { liveCategoryLevels } from '../../chart/render/chart-view-families';
import { categoryLevelSource, categoryPaths } from '../../chart/category-levels';
import { editChartSpace } from '../../chart/edit/draft';

/** Maximum cells reread for one chart cache; larger references retain their existing data. */
const MAX_CHART_CACHE_CELLS = 10_000;

/** Reads at most `maxCells` stored range values without recalculating or mutating the workbook. */
function referenceValues(
	workbook: Workbook,
	sheet: Worksheet,
	ref: string | undefined,
	maxCells = MAX_CHART_CACHE_CELLS,
): CellValue[] | undefined {
	if (!ref) return undefined;
	const target = resolveSparklineRange(workbook, sheet, ref);
	if (!target) return undefined;
	const { range } = target;
	const count = rangeSize(range);
	if (
		!Number.isSafeInteger(count) ||
		count < 1 ||
		count > maxCells ||
		range.end.row > MAX_ROW ||
		range.end.col > MAX_COL
	)
		return undefined;
	const values: CellValue[] = [];
	for (let row = range.start.row; row <= range.end.row; row++)
		for (let col = range.start.col; col <= range.end.col; col++)
			values.push(getValue(target.sheet, row, col));
	return values;
}

/**
 * A serialization-only chart with bounded local-range caches. Oversized or unresolvable
 * references keep their imported caches; series names refresh only from single-cell ranges.
 * Charts carried from the source package never use this helper.
 */
export function chartWithCurrentCaches(
	workbook: Workbook,
	sheet: Worksheet,
	chart: ChartObject,
): ChartObject {
	// The report cells contain subtotals and headers that are not plotted.
	if (chart.chartSpace?.pivotSource) return chart;
	const refreshed = new Map<number, string[][]>();
	const cached: ChartObject = {
		...chart,
		series: chart.series.map((series, index) => {
			const values = referenceValues(workbook, sheet, series.valuesRef);
			const categories = referenceValues(workbook, sheet, series.categoriesRef);
			const name = referenceValues(workbook, sheet, series.nameRef, 1);
			const source = chart.chartSpace?.plotArea.groups[0]?.series[index]?.categories;
			const hierarchy = source?.kind === 'multiLvlStrRef';
			if (
				hierarchy &&
				categories &&
				!source.levels?.some((level) => level.viewLength !== undefined)
			) {
				const levels = liveCategoryLevels(series, categories, source.levels?.length);
				if (levels) refreshed.set(index, levels);
			}
			return {
				...series,
				...(name === undefined ? {} : { name: String(categoryValue(name[0] ?? null)) }),
				values:
					values?.map((value) =>
						typeof value === 'number' && Number.isFinite(value) ? value : null,
					) ?? series.values,
				// A rectangular category range cannot be written as a flat string cache.
				categories: hierarchy
					? series.categories
					: (categories?.map(categoryValue) ?? series.categories),
			};
		}),
	};
	if (chart.chartSpace) {
		const space = chartSpaceWithSeries(chart.chartSpace, chart, cached, true);
		cached.chartSpace = !refreshed.size
			? space
			: editChartSpace(space, (draft) => {
					for (const [index, levels] of refreshed) {
						const series = draft.plotArea.groups[0]!.series[index]!;
						series.categories = categoryLevelSource(levels, series.categories);
						cached.series[index]!.categories = categoryPaths(levels, levels[0]!.length);
					}
					const axis = cached.series.findIndex((s) => s.categories.length > 0);
					const levels = refreshed.get(axis);
					if (levels) cached.categoryLevels = levels;
				});
	}
	return cached;
}
