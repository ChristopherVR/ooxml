/**
 * `chart-data-grid-ops` - the edit operations behind the chart inspector's
 * spreadsheet-style data grid.
 *
 * Core already owns the immutable `PptxChartData` transforms (`chartDataAdd*`
 * / `chartDataRemove*` / `chartDataUpdatePoint`), but every binding still had
 * to repeat the same *policy* around them: auto-name the new row/column, refuse
 * to delete the last series or category (a chart with zero series is not
 * renderable and core throws on the next index), and drop non-numeric cell
 * input instead of writing `NaN` into the deck. That policy is what lives here.
 *
 * Guarded edits return `null` when the edit must not happen, so a caller can
 * write `const next = chartGridRemoveSeries(data, index); if (next) commit(next);` without
 * re-implementing the guards. Every edit does when the chart's data could not be
 * saved afterwards (`chartDataEditRefusal`).
 *
 * @module utils/chart-grid-operations
 */
import { categoryLevelsWithLabel } from '../../../chart/category-levels';
import { nextChartCategoryName, nextChartSeriesName } from '../../../chart/data-sheet';
import type { PptxChartData } from '../types/chart';
import { chartDataEditRefusal } from './chart-data-edit-refusal';
import {
	chartDataAddCategory,
	chartDataAddSeries,
	chartDataRemoveCategory,
	chartDataRemoveSeries,
	chartDataRowCount,
	chartDataUpdatePoint,
} from './chart-data-utils';

/** Append a zero-filled series named `Series N` (matches PowerPoint's naming). */
export function chartGridAddSeries(data: PptxChartData): PptxChartData | null {
	if (chartDataEditRefusal(data)) return null;
	return chartDataAddSeries(data, {
		name: nextChartSeriesName(data.series.length),
		values: Array.from({ length: chartDataRowCount(data) }, () => 0),
	});
}

/**
 * Remove one series, or `null` when it is the last one.
 *
 * A chart must keep at least one series: dropping the last leaves nothing to
 * plot and the grid would then have no column to add values back into.
 */
export function chartGridRemoveSeries(
	data: PptxChartData,
	seriesIndex: number,
): PptxChartData | null {
	if (chartDataEditRefusal(data)) return null;
	if (
		data.series.length <= 1 ||
		!Number.isInteger(seriesIndex) ||
		seriesIndex < 0 ||
		seriesIndex >= data.series.length
	) {
		return null;
	}
	return chartDataRemoveSeries(data, seriesIndex);
}

/** Append a row named `Cat N` after all of the chart's data, with a zero in every series. */
export function chartGridAddCategory(data: PptxChartData): PptxChartData | null {
	if (chartDataEditRefusal(data)) return null;
	return chartDataAddCategory(data, nextChartCategoryName(chartDataRowCount(data)));
}

/**
 * Remove one category, or `null` when it is the last one.
 *
 * `followDataPoint` mirrors File > Options > Advanced > "Properties follow
 * chart data point for current workbook" (`chartPropertiesFollowDataPoint`):
 * when `true` (the default, and PowerPoint's own default), each series'
 * per-point manual formatting re-indexes along with the removed column
 * instead of staying pinned to its old numeric position. See
 * `chartDataRemoveCategory`.
 */
export function chartGridRemoveCategory(
	data: PptxChartData,
	categoryIndex: number,
	followDataPoint = true,
): PptxChartData | null {
	if (chartDataEditRefusal(data)) return null;
	const rows = chartDataRowCount(data);
	if (rows <= 1 || !Number.isInteger(categoryIndex) || categoryIndex < 0 || categoryIndex >= rows) {
		return null;
	}
	return chartDataRemoveCategory(data, categoryIndex, followDataPoint);
}

/** Rename one category label. */
export function chartGridSetCategoryLabel(
	data: PptxChartData,
	categoryIndex: number,
	label: string,
): PptxChartData | null {
	if (chartDataEditRefusal(data)) return null;
	if (
		!Number.isInteger(categoryIndex) ||
		categoryIndex < 0 ||
		categoryIndex >= data.categories.length
	) {
		return null;
	}
	return {
		...data,
		categories: data.categories.map((category, index) =>
			index === categoryIndex ? label : category,
		),
		...(data.categoryLevels
			? { categoryLevels: categoryLevelsWithLabel(data.categoryLevels, categoryIndex, label) }
			: {}),
	};
}

/**
 * Write one grid cell, or `null` when the raw input is not a finite number.
 *
 * Rejecting rather than coercing matters: `Number('')` is 0, so a coercing
 * implementation silently rewrites a cell to zero the moment the author clears
 * it to retype a value.
 */
export function chartGridSetCellValue(
	data: PptxChartData,
	seriesIndex: number,
	categoryIndex: number,
	raw: string,
): PptxChartData | null {
	if (chartDataEditRefusal(data)) return null;
	const value = Number.parseFloat(raw);
	if (!Number.isFinite(value)) {
		return null;
	}
	if (!Number.isInteger(seriesIndex) || seriesIndex < 0 || seriesIndex >= data.series.length) {
		return null;
	}
	if (
		!Number.isInteger(categoryIndex) ||
		categoryIndex < 0 ||
		categoryIndex >= chartDataRowCount(data)
	) {
		return null;
	}
	return chartDataUpdatePoint(data, seriesIndex, categoryIndex, value);
}
