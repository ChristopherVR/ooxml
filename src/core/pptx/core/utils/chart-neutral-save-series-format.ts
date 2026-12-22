/**
 * A series' own number format (`PptxChartSeries.numberFormat`) saved through the shared chart core
 * (docs/shared/agnostic-core-plan.md, chart step C3). The field is read from the series' label number
 * format (`c:ser/c:dLbls/c:numFmt`), falling back to the value cache's format code; the
 * object-tree writers never wrote it, so the edit was lost on save. It is written as the series'
 * label number format, not linked to the source (`setChartDataLabels` on the series), and a
 * series without labels of its own takes its group's switches so what it shows does not change.
 * Clearing it goes back to the source's format, or to General when the format came from the source
 * (`clearChartSeriesNumberFormat`).
 *
 * @module utils/chart-neutral-save-series-format
 */

import { clearChartSeriesNumberFormat, setChartDataLabels } from '../../../chart/index';
import type { PptxChartData } from '../types';
import type { NeutralChartEdit } from './chart-neutral-save-plan';

export function planNeutralSeriesNumberFormat(
	before: PptxChartData,
	probe: PptxChartData,
	edits: NeutralChartEdit[],
): void {
	if (before.series.length !== probe.series.length) return;
	probe.series.forEach((series, index) => {
		const was = before.series[index]!.numberFormat;
		const now = series.numberFormat;
		if ((was || undefined) === (now || undefined)) return;
		edits.push((space) =>
			now
				? setChartDataLabels(space, { numberFormat: now }, { series: index })
				: clearChartSeriesNumberFormat(space, index),
		);
		if (was === undefined) delete series.numberFormat;
		else series.numberFormat = was;
	});
}
