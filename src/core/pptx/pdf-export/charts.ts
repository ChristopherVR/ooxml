import { XMLBuilder } from 'fast-xml-parser';
import {
	chartDrawingColorFromHex,
	chartSummaryFromSpace,
	chartSummaryView,
	chartThemePalette,
	parseChartSpace,
	readChartFormatting,
	renderChartSvg,
	THEME_SLOTS,
	type ChartStyleDefinition,
	type ChartSummary,
	type ChartSummaryType,
	type ChartSvgOptions,
	type ChartStyleEntry,
	type ChartStylePart,
	type ChartTextProperties,
} from 'ooxml-core/chart';
import { parseXml, type XmlElement } from 'ooxml-core/xml';
import { staticPdfText, type PdfFontSet } from '../../pdf/write';
import type {
	ChartPptxElement,
	PptxChartData,
	PptxChartLegendTextStyle,
	PptxTheme,
	XmlObject,
} from '../core/types';
import { applyChartManualLayout } from '../core/utils/chart-layout';
import { applyChartTitleToXml } from '../core/utils/chart-title-serializer';
import { buildChartSpaceXml } from '../core/utils/chart-xml-generator';
import { xmlChild, xmlPath } from '../core/utils/xml-access';

const chartXml = new XMLBuilder({ ignoreAttributes: false, suppressBooleanAttributes: false });

function chartTextProperties(style: PptxChartLegendTextStyle = {}): ChartTextProperties {
	const { fontFamily, fontSize, bold, italic, color } = style;
	const textColor = color && chartDrawingColorFromHex(color);
	return {
		...(fontFamily && { typeface: fontFamily }),
		...(fontSize !== undefined && { fontSize }),
		...(bold !== undefined && { bold }),
		...(italic !== undefined && { italic }),
		...(textColor && { textColor }),
	};
}

/** The generated ChartML carries the plot data, while the model retains the authored text style. */
function pdfChartFormatting(
	chart: PptxChartData,
	formatting: ChartStyleDefinition | undefined,
): ChartStyleDefinition {
	const { style, axes } = chart;
	const root: ChartStyleDefinition = formatting ?? { entries: {}, sourceXml: '' };
	const entries = { ...root.entries };
	// Automatic chart-area paint in a presentation is transparent.
	const area = entries.chartArea;
	if (!area?.fill)
		entries.chartArea = { ...area, sourceXml: area?.sourceXml ?? '', fill: { kind: 'none' } };
	// The classic series and point labels resolve their own direct text properties.
	delete entries.dataLabel;
	const addText = (part: ChartStylePart, text: ChartTextProperties) => {
		if (Object.keys(text).length)
			entries[part] = { ...(entries[part] ?? { sourceXml: '' }), ...text };
	};
	// PowerPoint-native PDFs use these defaults for unstyled chart titles.
	const title: ChartTextProperties = {
		...(style?.styleId === undefined &&
			style?.textStyle?.fontSize === undefined && { fontSize: 18, typeface: 'Arial', bold: false }),
		...chartTextProperties({
			fontFamily: style?.titleFontFamily,
			fontSize: style?.titleFontSize,
			bold: style?.titleFontBold,
			color: style?.titleFontColor,
		}),
	};
	const titleEntry = entries['title'];
	if (titleEntry || Object.keys(title).length) {
		// Rich titles resolve paragraph/run overrides against these same element defaults.
		entries['title'] = {
			...title,
			...(titleEntry ?? { sourceXml: '' }),
			textBodyStyle: { ...title, ...titleEntry?.textBodyStyle },
		};
	}

	addText('legend', chartTextProperties(style?.legendTextStyle));
	const cat = axes?.find((axis) => axis.axisType === 'catAx' || axis.axisType === 'dateAx');
	const val = axes?.find((axis) => axis.axisType === 'valAx');
	for (const [part, axis] of [
		['categoryAxis', cat],
		['valueAxis', val],
	] as const) {
		addText(
			part,
			chartTextProperties({
				fontFamily: axis?.fontFamily,
				fontSize: axis?.fontSize,
				bold: axis?.fontBold,
				color: axis?.fontColor,
			}),
		);
	}
	const defaults = chartTextProperties(style?.textStyle);
	const textDefaults: ChartStyleEntry = { sourceXml: '', ...root.textDefaults, ...defaults };
	return {
		...root,
		entries,
		...(Object.keys(defaults).length && { textDefaults }),
	};
}

function chartXmlForPdf(data: PptxChartData): XmlObject {
	const tree = buildChartSpaceXml(data, { combinationGroups: true });
	const chart = xmlPath(tree, 'c:chartSpace', 'c:chart');
	if (!chart || (!data.titleRuns?.length && data.style?.hasTitle !== false)) return tree;

	// Build the projected title fresh so the save serializer can emit every authored run.
	delete chart['c:title'];
	const localName = (name: string) => name.replace(/^.*:/u, '');
	applyChartTitleToXml(
		chart,
		{
			title: data.title ?? data.titleRuns?.[0]?.text,
			titleRuns: data.titleRuns,
			hasTitle: data.style?.hasTitle,
		},
		localName,
	);
	applyChartManualLayout(xmlChild(chart, 'c:title'), data.layouts?.title, localName);
	return tree;
}

function chartPdfTextWidth(fonts: PdfFontSet): NonNullable<ChartSvgOptions['measureText']> {
	return (content, font) => {
		const match = /^(normal|italic) (normal|bold) ([0-9.]+)px (.+)$/u.exec(font);
		if (!match?.[4]) return NaN;
		return staticPdfText(
			content,
			{
				family: match[4],
				size: Number(match[3]),
				bold: match[2] === 'bold',
				italic: match[1] === 'italic',
			},
			fonts,
		).width;
	};
}

const CHART_EX_MAP: Readonly<Record<string, ChartSummaryType>> = {
	waterfall: 'waterfall',
	histogram: 'histogram',
	treemap: 'treemap',
	sunburst: 'sunburst',
	funnel: 'funnel',
	boxWhisker: 'boxWhisker',
	map: 'regionMap',
};

function buildChartExSummary(chartData: PptxChartData, chartType: ChartSummaryType): ChartSummary {
	const legendPos = chartData.style?.legendPosition;
	const mappedLegendPos =
		legendPos === 'r' || legendPos === 'l' || legendPos === 't' || legendPos === 'b'
			? legendPos
			: undefined;
	return {
		chartType,
		...(chartData.title && { title: chartData.title }),
		showLegend: chartData.style?.hasLegend ?? false,
		...(mappedLegendPos && { legendPosition: mappedLegendPos }),
		formatting: pdfChartFormatting(chartData, undefined),
		...((chartType === 'treemap' || chartType === 'sunburst') && {
			hierarchy: { levels: [chartData.categories] },
		}),
		series: chartData.series.map((s) => {
			const color = s.color ? chartDrawingColorFromHex(s.color) : null;
			return {
				name: s.name,
				categories: chartData.categories,
				values: s.values,
				...(color ? { fill: { kind: 'solid' as const, color } } : {}),
			};
		}),
	};
}

/** The shared plot painter layers these chart families over the same category axis. */
function supportsSeriesGroups(chart: PptxChartData): boolean {
	if (chart.chartType !== 'combo')
		return chart.series.every(
			({ seriesChartType }) => !seriesChartType || seriesChartType === chart.chartType,
		);
	if (chart.barDirection === 'bar') return false;
	const first = chart.series[0]?.seriesChartType ?? 'bar';
	return (
		['bar', 'line', 'area'].includes(first) &&
		chart.series.every(
			({ seriesChartType: type }) =>
				!type || ['bar', 'line', 'area'].includes(type) || (first === 'bar' && type === 'stock'),
		)
	);
}

/** Uses current slide values and chart formatting without needing the source package. */
export function renderPdfChart(
	element: ChartPptxElement,
	theme: PptxTheme | undefined,
	fonts?: PdfFontSet,
) {
	const { chartData, width, height } = element;
	if (
		!chartData ||
		!chartData.series.some((series) => series.values.some(Number.isFinite)) ||
		!supportsSeriesGroups(chartData) ||
		!(width > 0 && height > 0 && Number.isFinite(width + height))
	)
		return undefined;

	const minorFamily = theme?.fontScheme?.minorFont?.latin;
	const palette = chartThemePalette(undefined, {
		...(theme?.fontScheme?.majorFont?.latin && { major: theme.fontScheme.majorFont.latin }),
		...(minorFamily && { minor: minorFamily }),
	});
	const colors = theme?.colorScheme;
	if (colors) palette.colors = THEME_SLOTS.map((slot) => colors[slot]);

	const chartExType = Object.hasOwn(CHART_EX_MAP, chartData.chartType)
		? CHART_EX_MAP[chartData.chartType]
		: undefined;
	if (chartExType) {
		const summary = buildChartExSummary(chartData, chartExType);
		return renderChartSvg(chartSummaryView(summary, palette), width, height, {
			...(minorFamily && { defaultFontFamily: minorFamily }),
			powerpointPrint: fonts ? { measureText: chartPdfTextWidth(fonts) } : {},
		});
	}

	// Use the existing generator to project the PowerPoint model into the shared chart painter.
	let root: XmlElement;
	try {
		const xml: string = chartXml.build(chartXmlForPdf(chartData));
		root = parseXml(xml, { label: 'PowerPoint PDF chart' }).documentElement;
	} catch {
		return undefined;
	}
	const { chartSpace } = parseChartSpace(root);
	const formatting = pdfChartFormatting(chartData, readChartFormatting(root));
	const summary = chartSummaryFromSpace(chartSpace, { formatting });
	return renderChartSvg(
		chartSummaryView(summary, palette, { powerpointPlotHeight: height }),
		width,
		height,
		{
			...(minorFamily && { defaultFontFamily: minorFamily }),
			powerpointPrint: fonts ? { measureText: chartPdfTextWidth(fonts) } : {},
		},
	);
}
