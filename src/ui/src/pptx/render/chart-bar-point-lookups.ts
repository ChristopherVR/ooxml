import type { PptxChartDataPoint, PptxChartSeries } from 'ooxml-core/pptx';

type SeriesPoints = ReadonlyMap<number, PptxChartDataPoint>;

/** Scoped to one clustered-bar render so a later chart edit always uses its current overrides. */
export function indexChartBarPoints(
	series: readonly PptxChartSeries[],
): (SeriesPoints | undefined)[] | undefined {
	let bySeries: (SeriesPoints | undefined)[] | undefined;
	series.forEach(({ dataPoints }, seriesIndex) => {
		if (!dataPoints || dataPoints.length < 2) return;
		const indexed = new Map<number, PptxChartDataPoint>();
		for (const point of dataPoints) {
			if (!Number.isNaN(point.idx) && !indexed.has(point.idx)) indexed.set(point.idx, point);
		}
		(bySeries ??= [])[seriesIndex] = indexed;
	});
	return bySeries;
}
