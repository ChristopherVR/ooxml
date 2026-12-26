/**
 * The Text Options (`c:txPr`) in effect for a chart element: its own over the
 * chart area's, which apply to every text of the chart.
 *
 * @module render/chart-format/chart-format-text-options
 */
import type { PptxChartData, PptxChartElementText } from 'ooxml-core/pptx';

/** The text options of `key` over the chart area's (chart-wide) ones. */
export function effectiveTextFormat(
	data: PptxChartData,
	key: string,
): PptxChartElementText | undefined {
	const formats = data.elementFormats;
	const own = formats?.[key];
	const base = formats?.chartArea;
	const pick = (record: typeof own) => (record && !record.reset ? record.text : undefined);
	const ownText = pick(own);
	const baseText = key === 'chartArea' ? undefined : pick(base);
	if (!ownText && !baseText) return undefined;
	return {
		...baseText,
		...ownText,
		...(baseText?.effects || ownText?.effects
			? { effects: { ...baseText?.effects, ...ownText?.effects } }
			: {}),
	};
}
