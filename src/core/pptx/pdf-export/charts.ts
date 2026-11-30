import { XMLBuilder } from 'fast-xml-parser';
import {
	chartSummaryFromSpace,
	chartSummaryView,
	chartThemePalette,
	parseChartSpace,
	readChartFormatting,
	renderChartSvg,
	THEME_SLOTS,
} from 'ooxml-core/chart';
import { parseXml, type XmlElement } from 'ooxml-core/xml';
import type { ChartPptxElement, PptxTheme } from '../core/types';
import { buildChartSpaceXml } from '../core/utils/chart-xml-generator';

const chartXml = new XMLBuilder({ ignoreAttributes: false, suppressBooleanAttributes: false });

/** Uses current slide values and chart formatting without needing the source package. */
export function renderPdfChart(element: ChartPptxElement, theme: PptxTheme | undefined) {
	const { chartData, width, height } = element;
	if (
		chartData?.chartType !== 'bar' ||
		!chartData.series.some((series) => series.values.some(Number.isFinite)) ||
		chartData.series.some((series) => series.seriesChartType && series.seriesChartType !== 'bar') ||
		!(width > 0 && height > 0 && Number.isFinite(width + height))
	)
		return undefined;

	// Use the existing generator to project the PowerPoint model into the shared chart painter.
	let root: XmlElement;
	try {
		const xml: string = chartXml.build(buildChartSpaceXml(chartData));
		root = parseXml(xml, { label: 'PowerPoint PDF chart' }).documentElement;
	} catch {
		return undefined;
	}
	const { chartSpace } = parseChartSpace(root);
	const formatting = readChartFormatting(root);
	const summary = chartSummaryFromSpace(chartSpace, formatting ? { formatting } : undefined);
	const minorFamily = theme?.fontScheme?.minorFont?.latin;
	const palette = chartThemePalette(undefined, {
		...(theme?.fontScheme?.majorFont?.latin && { major: theme.fontScheme.majorFont.latin }),
		...(minorFamily && { minor: minorFamily }),
	});
	const colors = theme?.colorScheme;
	if (colors) palette.colors = THEME_SLOTS.map((slot) => colors[slot]);
	return renderChartSvg(
		chartSummaryView(summary, palette),
		width,
		height,
		minorFamily ? { defaultFontFamily: minorFamily } : undefined,
	);
}
