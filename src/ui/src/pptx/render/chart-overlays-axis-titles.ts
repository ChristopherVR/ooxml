/**
 * chart-overlays-axis-titles.ts: `computeAxisTitlePrimitives`, building the
 * `SvgText[]` of the axis titles beside the plot. Where each goes, and the
 * band kept for it, is decided in `chart-axis-title-layout.ts`.
 *
 * @module chart-overlays-axis-titles
 */

import type { PptxChartData } from 'ooxml-core/pptx';

import { axisTitleTexts, planAxisTitles } from './chart-axis-title-layout';
import type { PlotLayout, SvgText } from './chart-view-model';

/** Fill colour for axis title text. */
const AXIS_TITLE_COLOR = '#475569';

/**
 * Build `SvgText[]` for the titles of the category and value axes, turned as
 * the file asks and otherwise along their side of the plot. The secondary
 * value axis draws its own (`buildSecondaryAxis`).
 *
 * @param chartData  Full parsed chart data.
 * @param layout     Plot-area bounding box.
 */
export function computeAxisTitlePrimitives(
	chartData: PptxChartData,
	layout: PlotLayout,
): SvgText[] {
	const titles =
		layout.axisTitles ??
		planAxisTitles(chartData, { width: layout.svgWidth, height: layout.svgHeight });
	return titles
		.filter((title) => !title.secondaryValue)
		.flatMap((title) =>
			axisTitleTexts(title, layout, { fill: AXIS_TITLE_COLOR, fontWeight: 'bold' }),
		);
}
