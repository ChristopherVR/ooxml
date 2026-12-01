import { hasManualLayoutFields, type ChartFrameSize } from '../manual-layout';
import { chartPointsToPixels } from './chart-appearance';
import { chartTextAttributes } from './chart-svg-appearance';
import { CHART_INSET_PX, type Rect } from './chart-svg-util';
import type { ChartViewModel } from './chart-view';

interface PrintPlotMetrics {
	frame: ChartFrameSize;
	top: number;
	valueFontSize: number;
	categoryFontSize: number;
	valueLabelWidth: number | undefined;
	categoryLabels: boolean;
	rightCategoryHalfWidth: number;
}

/** Chart-frame and font-relative reservations observed in PowerPoint 16 PDF exports. */
export function powerpointPrintPlot(
	model: ChartViewModel,
	metrics: PrintPlotMetrics,
): Rect | undefined {
	if (
		(model.type !== 'column' && model.type !== 'line' && model.type !== 'area') ||
		model.horizontal ||
		model.dataTable ||
		model.secondaryAxis ||
		model.axes?.category?.source.position === 't' ||
		(model.showLegend && model.legendPosition !== 'b') ||
		hasManualLayoutFields(model.plotLayout) ||
		hasManualLayoutFields(model.titleLayout) ||
		hasManualLayoutFields(model.legendLayout)
	)
		return undefined;

	// The outside inset stays fixed as the chart frame grows. Tick-label bands follow the text.
	const inset = chartPointsToPixels(11);
	const titleHeight = Math.max(0, metrics.top - CHART_INSET_PX);
	const titleBand = titleHeight ? titleHeight + chartPointsToPixels(1.5) : 0;
	const valueBand =
		metrics.valueLabelWidth === undefined ? 0 : metrics.valueLabelWidth + metrics.valueFontSize / 2;
	const categoryBand = metrics.categoryLabels ? metrics.categoryFontSize * 1.4 : 0;
	const legendAttrs = chartTextAttributes(model, 'legend');
	const legendBand =
		model.showLegend && !model.legendOverlay
			? (legendAttrs.size ?? 10) * 1.2 + chartPointsToPixels(12)
			: 0;

	const x = inset + valueBand;
	const y = inset + titleBand;
	const w = metrics.frame.width - x - inset - metrics.rightCategoryHalfWidth;
	const h = metrics.frame.height - y - inset - categoryBand - legendBand;
	return w > 0 && h > 0 ? { x, y, w, h } : undefined;
}
